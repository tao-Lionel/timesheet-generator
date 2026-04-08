---
name: timesheet-generator
description: Generate Excel timesheets from structured JSON, OCR text, or images. Use when the user uploads schedule or timesheet images and wants an Excel output plus a machine-readable report.
---

# Timesheet Generator

将排班图、OCR 文本或结构化 JSON 转成 Excel 工时表，并始终输出一份报告文件说明成功、失败、警告和校验问题。

## 能力范围

- 支持 `JSON -> Excel`
- 支持 `结构化 OCR 文本 -> Excel`
- 支持 `图片 -> 本地 Tesseract OCR -> 解析 -> Excel`
- 始终输出 `report.json`
- 内置数据校验、按月过滤、排除员工、模板样式继承

## 目录结构

```text
timesheet-generator/
├── SKILL.md
├── config.json
├── 示例工时表.xlsx
├── examples/
│   ├── sample_timesheet.json
│   └── sample_ocr.txt
├── scripts/
│   └── generator.py
└── tests/
    └── test_generator.py
```

## 使用方式

### 1. 结构化 JSON

```bash
python scripts/generator.py --input-json examples/sample_timesheet.json --output 工时表.xlsx --report 工时表报告.json
```

### 2. OCR 文本

```bash
python scripts/generator.py --ocr-text examples/sample_ocr.txt --output 工时表.xlsx --report 工时表报告.json
```

### 3. 图片

```bash
python scripts/generator.py --images ./schedule1.png ./schedule2.jpg --output 工时表.xlsx --report 工时表报告.json
```

如果不传 `--images`，脚本会扫描 `--scan-dir` 目录下的图片文件。

## OCR 说明

- 默认使用本地 `pytesseract`
- 需要系统可执行的 `tesseract.exe`
- 如果本机没有 Tesseract，脚本不会假装成功，而是：
  - 在报告里写明 OCR 引擎不可用
  - 返回非 0 退出码
  - 提示改用 `--input-json` 或 `--ocr-text`

## OCR 文本格式

推荐的结构化 OCR 文本格式如下：

```text
Week: 第一周（3月1日-3月7日）
Dates: 3月1日 | 3月2日 | 3月3日
Employee: 张三
Work: 13:00-22:30 | 休息 | 10:30-22:30
Rest: 休息1小时 |  | 休息1.5小时
Hours: 8.5 | 休息 | 10.5

Employee: 李四
Work: 10:30-20:30 | 13:00-22:30 | 13:00-22:30
Rest: 休息1小时 | 休息1小时 | 休息1小时
Hours: 8.5 | 8.5 | 8.5
```

也支持中文标签：

- `周次`
- `日期`
- `员工`
- `工作时间`
- `休息时间`
- `工时`

## JSON 数据格式

```json
{
  "weeks": [
    {
      "title": "第一周（3月1日-3月7日）",
      "dates": ["3月1日", "3月2日", "3月3日"],
      "employees": [
        {
          "name": "张三",
          "work_time": ["13:00-22:30", "休息", "10:30-22:30"],
          "rest_time": ["休息1小时", "", "休息1.5小时"],
          "hours": ["8.5", "休息", "10.5"],
          "weekly_total": "19"
        }
      ]
    }
  ]
}
```

## 数据规则

- `hours` 只保留纯数字字符串，不带 `h`
- `weekly_total` 也只保留纯数字字符串，不带 `h`
- Excel 输出中的工时单元格写入数字，不追加 `h`
- 休息日填 `休息`
- 按月过滤后，非本月日期仍保留日期列，但员工的 `work_time`、`rest_time`、`hours` 单元格留空，不标记为 `休息`

## 运行结果

成功时输出：

- Excel 工时表
- 报告 JSON

报告里包含：

- 输入模式
- 发现的图片
- 使用的 OCR 引擎
- 解析出的周数
- 校验错误
- 普通警告
- 原始 OCR 文本预览
- 最终输出文件路径

## 配置项

`config.json` 支持以下字段：

- `excluded_employees`: 生成前剔除的员工名单
- `template_file`: Excel 样式模板
- `default_output`: 默认输出文件名
- `default_report`: 默认报告文件名
- `supported_image_extensions`: 支持扫描的图片扩展名
- `max_work_hours_per_day`: 单日最大工时
- `employee_name_length`: 员工姓名长度限制
- `ocr_languages`: Tesseract 语言包，例如 `chi_sim+eng`
- `scan_recursively`: 是否递归扫描目录
- `tesseract_cmd`: 自定义 Tesseract 可执行文件路径

## 失败兜底

- 找不到图片时，报告会提示没有可用输入
- OCR 不可用时，报告会提示安装 Tesseract 或改走 JSON/文本模式
- OCR 成功但解析失败时，报告会保留 OCR 文本预览，方便人工修正
- 数据校验失败时，报告会列出具体字段问题，不会生成错误 Excel

## 测试

```bash
pytest tests/test_generator.py
```

## 依赖

基础依赖：

```bash
pip install openpyxl pytest pillow pytesseract opencv-python
```

如果要直接 OCR 图片，还需要安装系统级 Tesseract。
