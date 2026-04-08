# -*- coding: utf-8 -*-
"""Timesheet generator skill entrypoint.

This script supports three input modes:
1. Structured JSON data.
2. Structured OCR text files.
3. Image files processed with local Tesseract OCR.

The CLI always writes a machine-readable report so failures are visible.
"""

from __future__ import annotations

import argparse
import copy
import json
import os
import re
import shutil
import sys
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Iterable

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

try:
    import cv2  # type: ignore
except ImportError:  # pragma: no cover
    cv2 = None

try:
    from PIL import Image
except ImportError:  # pragma: no cover
    Image = None

try:
    import pytesseract
except ImportError:  # pragma: no cover
    pytesseract = None


SKILL_DIR = Path(__file__).resolve().parent.parent
CONFIG_PATH = SKILL_DIR / "config.json"

REST_MARKERS = {"", "休息", "休", "rest", "off", "off-duty"}
DATE_PATTERN = re.compile(r"(\d{1,2})月(\d{1,2})日")
SUPPORTED_IMAGE_EXTENSIONS = (".jpg", ".jpeg", ".png", ".bmp", ".webp")


def load_config(config_path: Path = CONFIG_PATH) -> dict[str, Any]:
    if config_path.exists():
        return json.loads(config_path.read_text(encoding="utf-8"))
    return {
        "excluded_employees": [],
        "template_file": "示例工时表.xlsx",
        "default_output": "工时表.xlsx",
        "default_report": "timesheet-report.json",
        "supported_image_extensions": list(SUPPORTED_IMAGE_EXTENSIONS),
        "max_work_hours_per_day": 24,
        "employee_name_length": {"min": 1, "max": 20},
        "ocr_languages": "chi_sim+eng",
        "scan_recursively": False,
    }


CONFIG = load_config()


def resolve_template_path(config: dict[str, Any]) -> Path:
    template_file = config.get("template_file", "示例工时表.xlsx")
    return (SKILL_DIR / template_file).resolve()


def normalize_value_list(raw: str) -> list[str]:
    if "|" in raw:
        parts = [part.strip() for part in raw.split("|")]
    elif "\t" in raw:
        parts = [part.strip() for part in raw.split("\t")]
    elif "，" in raw:
        parts = [part.strip() for part in raw.split("，")]
    else:
        parts = [part.strip() for part in raw.split(",")]
    return parts


def normalize_hours_string(value: Any) -> str:
    if value is None:
        return "休息"
    text = str(value).strip()
    if text == "":
        return ""
    if text.lower() in REST_MARKERS:
        return "休息"
    if re.fullmatch(r"\d+(\.\d+)?h?", text, re.IGNORECASE):
        return re.sub(r"[hH]$", "", text)
    return text


def parse_hours_value(hour_str: Any) -> float:
    if hour_str is None:
        return 0.0
    text = str(hour_str).strip()
    if not text or text.lower() in REST_MARKERS:
        return 0.0
    match = re.fullmatch(r"(\d+(?:\.\d+)?)h?", text, re.IGNORECASE)
    return float(match.group(1)) if match else 0.0


def calculate_weekly_total(hours_list: Iterable[Any]) -> float:
    return sum(parse_hours_value(item) for item in hours_list)


def identify_main_month(weeks: list[dict[str, Any]]) -> int | None:
    month_counts: dict[int, int] = {}
    for week in weeks:
        for date_text in week.get("dates", []):
            match = DATE_PATTERN.search(str(date_text))
            if match:
                month = int(match.group(1))
                month_counts[month] = month_counts.get(month, 0) + 1
    return max(month_counts, key=month_counts.get) if month_counts else None


def filter_by_month(weeks: list[dict[str, Any]], main_month: int | None) -> list[dict[str, Any]]:
    if main_month is None:
        return copy.deepcopy(weeks)

    filtered = copy.deepcopy(weeks)
    for week in filtered:
        for idx, date_text in enumerate(week.get("dates", [])):
            match = DATE_PATTERN.search(str(date_text))
            if match and int(match.group(1)) != main_month:
                for employee in week.get("employees", []):
                    if idx < len(employee["work_time"]):
                        employee["work_time"][idx] = ""
                    if idx < len(employee["rest_time"]):
                        employee["rest_time"][idx] = ""
                    if idx < len(employee["hours"]):
                        employee["hours"][idx] = ""
        for employee in week.get("employees", []):
            employee["weekly_total"] = f"{calculate_weekly_total(employee['hours']):g}"
    return filtered


def filter_excluded_employees(weeks: list[dict[str, Any]], excluded: list[str]) -> list[dict[str, Any]]:
    filtered = copy.deepcopy(weeks)
    for week in filtered:
        week["employees"] = [
            employee
            for employee in week.get("employees", [])
            if employee.get("name") not in excluded
        ]
    return filtered


def validate_timesheet_data(data: dict[str, Any], config: dict[str, Any]) -> tuple[bool, list[str]]:
    errors: list[str] = []

    if not isinstance(data, dict):
        return False, ["Data must be a JSON object."]
    weeks = data.get("weeks")
    if not isinstance(weeks, list) or not weeks:
        return False, ["Field 'weeks' must be a non-empty list."]

    max_hours = config.get("max_work_hours_per_day", 24)
    name_length = config.get("employee_name_length", {"min": 1, "max": 20})

    for week_index, week in enumerate(weeks, start=1):
        dates = week.get("dates")
        employees = week.get("employees")
        if not isinstance(dates, list) or not dates:
            errors.append(f"Week {week_index}: 'dates' must be a non-empty list.")
            continue
        if not isinstance(employees, list) or not employees:
            errors.append(f"Week {week_index}: 'employees' must be a non-empty list.")
            continue

        for employee_index, employee in enumerate(employees, start=1):
            name = employee.get("name")
            if not isinstance(name, str) or not name.strip():
                errors.append(f"Week {week_index} employee {employee_index}: missing name.")
                continue
            if not (name_length["min"] <= len(name.strip()) <= name_length["max"]):
                errors.append(
                    f"Week {week_index} employee '{name}': name length is outside "
                    f"{name_length['min']}-{name_length['max']}."
                )

            for field_name in ("work_time", "rest_time", "hours"):
                value = employee.get(field_name)
                if not isinstance(value, list):
                    errors.append(
                        f"Week {week_index} employee '{name}': '{field_name}' must be a list."
                    )
                    continue
                if len(value) != len(dates):
                    errors.append(
                        f"Week {week_index} employee '{name}': '{field_name}' length does not "
                        f"match dates length."
                    )

            for day_index, hour_value in enumerate(employee.get("hours", []), start=1):
                if str(hour_value).strip() in REST_MARKERS:
                    continue
                parsed = parse_hours_value(hour_value)
                if parsed == 0.0 and str(hour_value).strip().rstrip("hH") != "0":
                    errors.append(
                        f"Week {week_index} employee '{name}' day {day_index}: invalid hour "
                        f"value '{hour_value}'."
                    )
                if parsed > max_hours:
                    errors.append(
                        f"Week {week_index} employee '{name}' day {day_index}: hour value "
                        f"'{hour_value}' exceeds {max_hours}."
                    )

    return len(errors) == 0, errors


def load_template_styles(template_path: Path) -> dict[str, Any]:
    styles: dict[str, Any] = {
        "border": Border(
            left=Side(style="thin"),
            right=Side(style="thin"),
            top=Side(style="thin"),
            bottom=Side(style="thin"),
        ),
        "align": Alignment(horizontal="center", vertical="center"),
        "week_title_font": Font(bold=True, size=11),
        "header_fill": PatternFill("solid", fgColor="4472C4"),
        "header_font": Font(bold=True, size=11, color="FFFFFF"),
        "name_fill": PatternFill("solid", fgColor="FFF2CC"),
        "name_font": Font(bold=True, size=11),
        "data_font": Font(size=11),
        "total_font": Font(bold=True, size=11),
        "summary_title_font": Font(bold=True, size=14),
        "summary_title_fill": PatternFill("solid", fgColor="E7E6E6"),
        "monthly_total_font": Font(bold=True, size=12, color="C00000"),
        "col_widths": {"A": 15.0, "default": 13.0},
    }

    if not template_path.exists():
        return styles

    try:
        workbook = load_workbook(template_path)
        worksheet = workbook.active
        cell_map = {
            "header": "E2",
            "name": "A3",
            "total": "I5",
            "summary_title": "A51",
            "monthly_total": "G53",
        }

        header_cell = worksheet[cell_map["header"]]
        if header_cell.fill.fgColor and header_cell.fill.fgColor.rgb:
            styles["header_fill"] = PatternFill(
                "solid", fgColor=header_cell.fill.fgColor.rgb[-6:]
            )
        if header_cell.font:
            styles["header_font"] = Font(
                bold=bool(header_cell.font.bold),
                size=header_cell.font.size or 11,
                color=(
                    header_cell.font.color.rgb[-6:]
                    if header_cell.font.color and header_cell.font.color.rgb
                    else "FFFFFF"
                ),
            )

        name_cell = worksheet[cell_map["name"]]
        if name_cell.fill.fgColor and name_cell.fill.fgColor.rgb:
            styles["name_fill"] = PatternFill(
                "solid", fgColor=name_cell.fill.fgColor.rgb[-6:]
            )
        if name_cell.font:
            styles["name_font"] = Font(bold=True, size=name_cell.font.size or 11)

        total_cell = worksheet[cell_map["total"]]
        if total_cell.font:
            styles["total_font"] = Font(
                bold=bool(total_cell.font.bold),
                size=total_cell.font.size or 11,
            )

        summary_cell = worksheet[cell_map["summary_title"]]
        if summary_cell.font:
            styles["summary_title_font"] = Font(
                bold=True, size=summary_cell.font.size or 14
            )
        if summary_cell.fill.fgColor and summary_cell.fill.fgColor.rgb:
            styles["summary_title_fill"] = PatternFill(
                "solid", fgColor=summary_cell.fill.fgColor.rgb[-6:]
            )

        monthly_total_cell = worksheet[cell_map["monthly_total"]]
        if monthly_total_cell.font:
            styles["monthly_total_font"] = Font(
                bold=True,
                size=monthly_total_cell.font.size or 12,
                color=(
                    monthly_total_cell.font.color.rgb[-6:]
                    if monthly_total_cell.font.color and monthly_total_cell.font.color.rgb
                    else "C00000"
                ),
            )

        widths: dict[str, float] = {}
        for index in range(1, 20):
            letter = get_column_letter(index)
            width = worksheet.column_dimensions[letter].width
            if width:
                widths[letter] = width
        if widths:
            widths.setdefault("default", 13.0)
            styles["col_widths"] = widths

        workbook.close()
    except Exception:
        return styles

    return styles


def apply_cell(
    worksheet,
    row: int,
    column: int,
    value: Any,
    styles: dict[str, Any],
    font: Font | None = None,
    fill: PatternFill | None = None,
) -> None:
    cell = worksheet.cell(row=row, column=column, value=value)
    cell.alignment = styles["align"]
    cell.border = styles["border"]
    if font:
        cell.font = font
    if fill:
        cell.fill = fill


def create_timesheet_excel(
    data: dict[str, Any],
    output_file: Path,
    config: dict[str, Any] | None = None,
) -> Path:
    active_config = config or CONFIG
    is_valid, errors = validate_timesheet_data(data, active_config)
    if not is_valid:
        raise ValueError("Validation failed:\n" + "\n".join(f"- {item}" for item in errors))

    weeks = filter_excluded_employees(
        filter_by_month(data["weeks"], identify_main_month(data["weeks"])),
        active_config.get("excluded_employees", []),
    )
    styles = load_template_styles(resolve_template_path(active_config))

    for week in weeks:
        for employee in week["employees"]:
            employee["hours"] = [normalize_hours_string(item) for item in employee["hours"]]
            employee["hours_num"] = [parse_hours_value(item) for item in employee["hours"]]
            employee["weekly_total_num"] = calculate_weekly_total(employee["hours"])

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "工时汇总"
    row = 1

    for week in weeks:
        dates = week["dates"]
        last_col = len(dates) + 2

        worksheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=last_col)
        apply_cell(
            worksheet,
            row,
            1,
            week.get("title", ""),
            styles,
            font=styles["week_title_font"],
        )
        row += 1

        apply_cell(
            worksheet,
            row,
            1,
            "",
            styles,
            font=styles["header_font"],
            fill=styles["header_fill"],
        )
        for index, date_text in enumerate(dates, start=2):
            apply_cell(
                worksheet,
                row,
                index,
                date_text,
                styles,
                font=styles["header_font"],
                fill=styles["header_fill"],
            )
        apply_cell(
            worksheet,
            row,
            last_col,
            "本周汇总",
            styles,
            font=styles["header_font"],
            fill=styles["header_fill"],
        )
        row += 1

        for employee in week["employees"]:
            apply_cell(
                worksheet,
                row,
                1,
                employee["name"],
                styles,
                font=styles["name_font"],
                fill=styles["name_fill"],
            )
            for index, value in enumerate(employee["work_time"], start=2):
                apply_cell(worksheet, row, index, value, styles, font=styles["data_font"])
            row += 1

            apply_cell(worksheet, row, 1, "", styles, font=styles["data_font"])
            for index, value in enumerate(employee["rest_time"], start=2):
                apply_cell(worksheet, row, index, value, styles, font=styles["data_font"])
            row += 1

            apply_cell(worksheet, row, 1, "", styles, font=styles["data_font"])
            for index, value in enumerate(employee["hours_num"], start=2):
                raw_hour = employee["hours"][index - 2]
                display_value = value
                if raw_hour == "":
                    display_value = ""
                elif value <= 0:
                    display_value = "休息"
                apply_cell(
                    worksheet,
                    row,
                    index,
                    display_value,
                    styles,
                    font=styles["data_font"],
                )
            apply_cell(
                worksheet,
                row,
                last_col,
                employee["weekly_total_num"],
                styles,
                font=styles["total_font"],
            )
            row += 1

        row += 2

    names: list[str] = []
    for week in weeks:
        for employee in week["employees"]:
            if employee["name"] not in names:
                names.append(employee["name"])

    summary_last_col = len(weeks) + 2
    worksheet.merge_cells(
        start_row=row,
        start_column=1,
        end_row=row,
        end_column=summary_last_col,
    )
    apply_cell(
        worksheet,
        row,
        1,
        "月度工时汇总",
        styles,
        font=styles["summary_title_font"],
        fill=styles["summary_title_fill"],
    )
    row += 1

    apply_cell(
        worksheet,
        row,
        1,
        "员工",
        styles,
        font=styles["header_font"],
        fill=styles["header_fill"],
    )
    for index, _week in enumerate(weeks, start=2):
        apply_cell(worksheet, row, index, f"第{index - 1}周", styles, font=styles["data_font"])
    apply_cell(
        worksheet,
        row,
        summary_last_col,
        "月度总计",
        styles,
        font=styles["header_font"],
        fill=styles["header_fill"],
    )
    row += 1

    for name in names:
        apply_cell(
            worksheet,
            row,
            1,
            name,
            styles,
            font=styles["name_font"],
            fill=styles["name_fill"],
        )
        month_total = 0.0
        for week_index, week in enumerate(weeks, start=2):
            matching = next(
                (employee for employee in week["employees"] if employee["name"] == name),
                None,
            )
            if matching is not None:
                apply_cell(
                    worksheet,
                    row,
                    week_index,
                    matching["weekly_total_num"],
                    styles,
                    font=styles["total_font"],
                )
                month_total += matching["weekly_total_num"]
        apply_cell(
            worksheet,
            row,
            summary_last_col,
            month_total,
            styles,
            font=styles["monthly_total_font"],
        )
        row += 1

    widths = styles["col_widths"]
    max_columns = max(summary_last_col, max((len(week["dates"]) + 2 for week in weeks), default=2))
    for index in range(1, max_columns + 1):
        letter = get_column_letter(index)
        worksheet.column_dimensions[letter].width = widths.get(letter, widths.get("default", 13.0))

    output_file.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_file)
    return output_file.resolve()


def is_tesseract_available(config: dict[str, Any]) -> bool:
    if pytesseract is None or Image is None:
        return False
    configured_cmd = config.get("tesseract_cmd")
    if configured_cmd:
        pytesseract.pytesseract.tesseract_cmd = configured_cmd
    tesseract_cmd = getattr(pytesseract.pytesseract, "tesseract_cmd", "tesseract")
    return bool(shutil.which(tesseract_cmd))


def preprocess_image(image_path: Path):
    if cv2 is None:
        return Image.open(image_path) if Image is not None else None
    image = cv2.imread(str(image_path))
    if image is None:
        return None
    gray = cv2.cvtColor(image, cv2.COLOR_BGR2GRAY)
    threshold = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)[1]
    return threshold


def ocr_image_to_text(image_path: Path, config: dict[str, Any]) -> str:
    if not is_tesseract_available(config):
        raise RuntimeError(
            "Tesseract OCR is not available. Install tesseract.exe or provide "
            "--input-json / --ocr-text instead."
        )
    processed = preprocess_image(image_path)
    if processed is None:
        raise RuntimeError(f"Unable to load image '{image_path}'.")
    return pytesseract.image_to_string(
        processed,
        lang=config.get("ocr_languages", "chi_sim+eng"),
    ).strip()


def discover_image_files(
    explicit_paths: list[Path],
    scan_dir: Path,
    config: dict[str, Any],
) -> list[Path]:
    supported = {
        extension.lower()
        for extension in config.get("supported_image_extensions", list(SUPPORTED_IMAGE_EXTENSIONS))
    }
    discovered: list[Path] = []
    candidates = explicit_paths or [scan_dir]

    for candidate in candidates:
        candidate = candidate.resolve()
        if candidate.is_file():
            if candidate.suffix.lower() in supported:
                discovered.append(candidate)
            continue
        if candidate.is_dir():
            pattern = "**/*" if config.get("scan_recursively") else "*"
            for path in sorted(candidate.glob(pattern)):
                if path.is_file() and path.suffix.lower() in supported:
                    discovered.append(path.resolve())

    return discovered


def parse_json_payload(raw_text: str) -> dict[str, Any] | None:
    stripped = raw_text.strip()
    if not stripped:
        return None

    fenced = re.search(r"```json\s*(\{.*?\})\s*```", stripped, re.DOTALL)
    if fenced:
        stripped = fenced.group(1)

    if not stripped.startswith("{"):
        return None

    try:
        payload = json.loads(stripped)
    except json.JSONDecodeError:
        return None
    return payload if isinstance(payload, dict) and "weeks" in payload else None


@dataclass
class ParsedDocument:
    weeks: list[dict[str, Any]]
    warnings: list[str]


def parse_structured_text(raw_text: str, source_name: str) -> ParsedDocument:
    payload = parse_json_payload(raw_text)
    if payload is not None:
        return ParsedDocument(weeks=payload["weeks"], warnings=[])

    lines = [line.strip() for line in raw_text.splitlines() if line.strip()]
    weeks: list[dict[str, Any]] = []
    warnings: list[str] = []
    current_week: dict[str, Any] | None = None
    current_employee: dict[str, Any] | None = None

    def ensure_week(title: str) -> dict[str, Any]:
        nonlocal current_week, current_employee
        current_employee = None
        current_week = {"title": title, "dates": [], "employees": []}
        weeks.append(current_week)
        return current_week

    for line in lines:
        if line.startswith("#"):
            continue

        week_match = re.match(r"^(?:周次|Week(?: Title)?)\s*[:：]\s*(.+)$", line, re.IGNORECASE)
        if week_match:
            ensure_week(week_match.group(1).strip())
            continue
        if re.match(r"^第.+周", line):
            ensure_week(line)
            continue

        date_match = re.match(r"^(?:日期|Dates?)\s*[:：]\s*(.+)$", line, re.IGNORECASE)
        if date_match:
            if current_week is None:
                current_week = ensure_week(f"未命名周次 ({source_name})")
            current_week["dates"] = normalize_value_list(date_match.group(1))
            continue

        employee_match = re.match(r"^(?:员工|Employee)\s*[:：]\s*(.+)$", line, re.IGNORECASE)
        if employee_match:
            if current_week is None:
                current_week = ensure_week(f"未命名周次 ({source_name})")
            current_employee = {
                "name": employee_match.group(1).strip(),
                "work_time": [],
                "rest_time": [],
                "hours": [],
                "weekly_total": "",
            }
            current_week["employees"].append(current_employee)
            continue

        if current_employee is None:
            continue

        work_match = re.match(r"^(?:工作时间|上班|Work(?: Time)?)\s*[:：]\s*(.+)$", line, re.IGNORECASE)
        if work_match:
            current_employee["work_time"] = normalize_value_list(work_match.group(1))
            continue

        rest_match = re.match(r"^(?:休息时间|休息|Rest(?: Time)?)\s*[:：]\s*(.*)$", line, re.IGNORECASE)
        if rest_match:
            current_employee["rest_time"] = normalize_value_list(rest_match.group(1))
            continue

        hours_match = re.match(r"^(?:工时|Hours?)\s*[:：]\s*(.+)$", line, re.IGNORECASE)
        if hours_match:
            current_employee["hours"] = [normalize_hours_string(item) for item in normalize_value_list(hours_match.group(1))]
            current_employee["weekly_total"] = f"{calculate_weekly_total(current_employee['hours']):g}"
            continue

    for week in weeks:
        date_count = len(week["dates"])
        for employee in week["employees"]:
            for field_name in ("work_time", "rest_time", "hours"):
                values = employee[field_name]
                if len(values) < date_count:
                    values.extend(["" if field_name != "hours" else "休息"] * (date_count - len(values)))
                elif len(values) > date_count and date_count > 0:
                    employee[field_name] = values[:date_count]
            employee["hours"] = [normalize_hours_string(item) for item in employee["hours"]]
            employee["weekly_total"] = f"{calculate_weekly_total(employee['hours']):g}"

        if not week["employees"]:
            warnings.append(f"{source_name}: week '{week['title']}' has no parsed employees.")

    if not weeks:
        warnings.append(
            f"{source_name}: no week structure detected. Expected labeled text like "
            "'Week:', 'Dates:', 'Employee:', 'Work:', 'Rest:', 'Hours:'."
        )

    return ParsedDocument(weeks=weeks, warnings=warnings)


def read_text_documents(text_paths: list[Path]) -> list[tuple[str, str]]:
    documents: list[tuple[str, str]] = []
    for path in text_paths:
        documents.append((path.name, path.read_text(encoding="utf-8")))
    return documents


def build_data_from_sources(
    args: argparse.Namespace,
    config: dict[str, Any],
    report: dict[str, Any],
) -> dict[str, Any]:
    if args.input_json:
        payload = json.loads(Path(args.input_json).read_text(encoding="utf-8"))
        report["input_mode"] = "json"
        return payload

    documents: list[tuple[str, str]] = []
    if args.ocr_text:
        documents.extend(read_text_documents([Path(item) for item in args.ocr_text]))
        report["input_mode"] = "ocr_text"

    image_paths = discover_image_files(
        [Path(item) for item in args.images],
        Path(args.scan_dir),
        config,
    )
    report["discovered_images"] = [str(path) for path in image_paths]

    if image_paths:
        report["input_mode"] = "images"
        report["ocr_engine"] = "tesseract" if is_tesseract_available(config) else "unavailable"
        for image_path in image_paths:
            try:
                text = ocr_image_to_text(image_path, config)
                documents.append((image_path.name, text))
            except Exception as exc:
                report["errors"].append(str(exc))

    if not documents:
        raise RuntimeError(
            "No usable input found. Provide --input-json, --ocr-text, --images, or place "
            "supported images in the scan directory."
        )

    weeks: list[dict[str, Any]] = []
    for name, content in documents:
        parsed = parse_structured_text(content, name)
        weeks.extend(parsed.weeks)
        report["warnings"].extend(parsed.warnings)
        report.setdefault("raw_text_preview", {})[name] = content[:1000]

    if not weeks:
        raise RuntimeError(
            "OCR/text extraction succeeded but the parser could not build any week records. "
            "Inspect the report preview and provide structured OCR text or JSON."
        )

    return {"weeks": weeks}


def write_report(report_path: Path, report: dict[str, Any]) -> Path:
    report_path.parent.mkdir(parents=True, exist_ok=True)
    report_path.write_text(
        json.dumps(report, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return report_path.resolve()


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Generate Excel timesheet from JSON, OCR text, or images.")
    parser.add_argument("--input-json", help="Path to structured timesheet JSON.")
    parser.add_argument("--ocr-text", nargs="*", default=[], help="Paths to structured OCR text files.")
    parser.add_argument("--images", nargs="*", default=[], help="Image files or directories to OCR.")
    parser.add_argument("--scan-dir", default=".", help="Fallback directory to scan for images.")
    parser.add_argument("--output", help="Output Excel path.")
    parser.add_argument("--report", help="Report JSON path.")
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    config = load_config()
    report = {
        "started_at": datetime.utcnow().isoformat(timespec="seconds") + "Z",
        "success": False,
        "input_mode": None,
        "ocr_engine": None,
        "discovered_images": [],
        "warnings": [],
        "errors": [],
        "validation_errors": [],
    }

    output_path = Path(args.output or config.get("default_output", "工时表.xlsx"))
    report_path = Path(args.report or config.get("default_report", "timesheet-report.json"))

    try:
        data = build_data_from_sources(args, config, report)
        report["parsed_weeks"] = len(data.get("weeks", []))

        is_valid, validation_errors = validate_timesheet_data(data, config)
        if not is_valid:
            report["validation_errors"] = validation_errors
            raise ValueError("Validation failed.")

        final_output = create_timesheet_excel(data, output_path, config)
        report["output_file"] = str(final_output)
        report["success"] = True
    except Exception as exc:
        report["errors"].append(str(exc))
    finally:
        final_report = write_report(report_path, report)
        print(json.dumps({"success": report["success"], "report": str(final_report)}, ensure_ascii=False))

    return 0 if report["success"] else 1


if __name__ == "__main__":
    sys.exit(main())
