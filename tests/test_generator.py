import json
import sys
from pathlib import Path

import openpyxl


ROOT = Path(__file__).resolve().parents[1]
SCRIPTS_DIR = ROOT / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import generator


def sample_data():
    return {
        "weeks": [
            {
                "title": "第一周（3月31日-4月2日）",
                "dates": ["3月31日", "4月1日", "4月2日"],
                "employees": [
                    {
                        "name": "张三",
                        "work_time": ["10:00-18:00", "10:00-18:00", "休息"],
                        "rest_time": ["休息1小时", "休息1小时", ""],
                        "hours": ["8", "8", "休息"],
                        "weekly_total": "16",
                    },
                    {
                        "name": "王艳",
                        "work_time": ["10:00-18:00", "10:00-18:00", "10:00-18:00"],
                        "rest_time": ["休息1小时", "休息1小时", "休息1小时"],
                        "hours": ["8", "8", "8"],
                        "weekly_total": "24",
                    },
                ],
            }
        ]
    }


def test_parse_structured_text():
    raw = (
        "Week: 第一周（3月1日-3月3日）\n"
        "Dates: 3月1日 | 3月2日 | 3月3日\n"
        "Employee: 张三\n"
        "Work: 13:00-22:30 | 休息 | 10:30-22:30\n"
        "Rest: 休息1小时 |  | 休息1.5小时\n"
        "Hours: 8.5 | 休息 | 10.5\n"
    )
    parsed = generator.parse_structured_text(raw, "sample.txt")
    assert not parsed.warnings
    assert len(parsed.weeks) == 1
    week = parsed.weeks[0]
    assert week["title"] == "第一周（3月1日-3月3日）"
    assert week["dates"] == ["3月1日", "3月2日", "3月3日"]
    assert week["employees"][0]["name"] == "张三"
    assert week["employees"][0]["hours"] == ["8.5", "休息", "10.5"]


def test_create_timesheet_excel_filters_month_and_excluded(tmp_path):
    output = tmp_path / "timesheet.xlsx"
    result = generator.create_timesheet_excel(sample_data(), output, generator.CONFIG)
    assert result.exists()

    workbook = openpyxl.load_workbook(result)
    worksheet = workbook.active
    values = [cell for row in worksheet.iter_rows(values_only=True) for cell in row if cell is not None]
    assert "王艳" not in values
    assert "张三" in values
    assert "3月31日" in values
    assert 8 in values
    assert worksheet["B3"].value is None
    assert worksheet["C3"].value == "10:00-18:00"
    assert worksheet["B5"].value is None
    assert worksheet["C5"].value == 8


def test_main_json_input_writes_report_and_output(tmp_path):
    input_path = tmp_path / "input.json"
    output_path = tmp_path / "result.xlsx"
    report_path = tmp_path / "report.json"
    input_path.write_text(json.dumps(sample_data(), ensure_ascii=False), encoding="utf-8")

    exit_code = generator.main(
        [
            "--input-json",
            str(input_path),
            "--output",
            str(output_path),
            "--report",
            str(report_path),
        ]
    )

    assert exit_code == 0
    assert output_path.exists()
    report = json.loads(report_path.read_text(encoding="utf-8"))
    assert report["success"] is True
    assert report["input_mode"] == "json"
    assert report["output_file"].endswith("result.xlsx")


def test_main_fails_without_ocr_engine_for_images(tmp_path, monkeypatch):
    image_path = tmp_path / "sample.png"
    image_path.write_bytes(b"fake")
    report_path = tmp_path / "report.json"
    monkeypatch.setattr(generator, "is_tesseract_available", lambda config: False)

    exit_code = generator.main(
        [
            "--images",
            str(image_path),
            "--report",
            str(report_path),
        ]
    )

    assert exit_code == 1
    report = json.loads(report_path.read_text(encoding="utf-8"))
    assert report["success"] is False
    assert report["ocr_engine"] == "unavailable"
    assert report["errors"]
