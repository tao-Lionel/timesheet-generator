# Timesheet Generator

Generate Excel timesheets from structured JSON, OCR text, or schedule images.

## Features

- Generate `.xlsx` timesheets from JSON input
- Parse structured OCR text into timesheets
- Read schedule images through local Tesseract OCR
- Export a report JSON alongside the Excel output
- Validate input data before writing the workbook

## Project Structure

```text
timesheet-generator-repo/
├── config.json
├── examples/
│   ├── sample_ocr.txt
│   └── sample_timesheet.json
├── scripts/
│   ├── generator.py
│   └── 测试工时表.xlsx
├── tests/
│   └── test_generator.py
├── SKILL.md
└── 示例工时表.xlsx
```

## Requirements

- Python 3.11 or newer
- `openpyxl`
- `pytest` for tests
- `pytesseract` and local `tesseract` if you want image OCR input

## Usage

Generate from JSON:

```bash
python scripts/generator.py --input-json examples/sample_timesheet.json --output output.xlsx --report report.json
```

Generate from OCR text:

```bash
python scripts/generator.py --ocr-text examples/sample_ocr.txt --output output.xlsx --report report.json
```

Generate from images:

```bash
python scripts/generator.py --images schedule1.png schedule2.jpg --output output.xlsx --report report.json
```

## Test

```bash
pytest tests/test_generator.py
```

## Notes

- `config.json` contains defaults such as excluded employees, OCR language, and output names.
- Example Excel templates are included in the repository.
- Generated output files are ignored by `.gitignore`.
