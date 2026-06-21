"""Excel-compatible XLSX export for datasheet extraction results."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import xlsxwriter


TITLE_COLOR = "#1F4E78"
HEADER_COLOR = "#0F6B78"
LABEL_COLOR = "#D9EAF7"
WARNING_COLOR = "#FFF2CC"
GRID_COLOR = "#D9E1F2"


def _limit_columns(limit: dict[str, Any] | None) -> tuple[Any, Any, Any]:
    if not limit:
        return None, None, None
    return limit.get("value"), limit.get("expression"), limit.get("raw")


def _source_columns(source: dict[str, Any]) -> tuple[Any, Any, Any]:
    return source.get("page"), source.get("table"), source.get("row")


def _formats(workbook: xlsxwriter.Workbook) -> dict[str, Any]:
    base = {
        "font_name": "Aptos",
        "font_size": 10,
        "valign": "top",
        "bottom": 1,
        "bottom_color": GRID_COLOR,
    }
    return {
        "title": workbook.add_format(
            {
                "font_name": "Aptos Display",
                "font_size": 16,
                "bold": True,
                "font_color": "white",
                "bg_color": TITLE_COLOR,
                "valign": "vcenter",
            }
        ),
        "header": workbook.add_format(
            {
                "font_name": "Aptos",
                "font_size": 10,
                "bold": True,
                "font_color": "white",
                "bg_color": HEADER_COLOR,
                "align": "center",
                "valign": "vcenter",
                "text_wrap": True,
                "bottom": 1,
                "bottom_color": GRID_COLOR,
            }
        ),
        "label": workbook.add_format(
            {
                **base,
                "bold": True,
                "bg_color": LABEL_COLOR,
            }
        ),
        "text": workbook.add_format(base),
        "wrapped": workbook.add_format({**base, "text_wrap": True}),
        "number": workbook.add_format(
            {
                **base,
                "align": "right",
                "num_format": "General",
            }
        ),
        "warning_label": workbook.add_format(
            {
                **base,
                "bold": True,
                "bg_color": WARNING_COLOR,
            }
        ),
        "warning": workbook.add_format(
            {
                **base,
                "bg_color": WARNING_COLOR,
                "text_wrap": True,
            }
        ),
    }


def _write_value(
    worksheet: xlsxwriter.worksheet.Worksheet,
    row: int,
    column: int,
    value: Any,
    formats: dict[str, Any],
    wrapped: bool = False,
) -> None:
    if value is None:
        worksheet.write_blank(row, column, None, formats["text"])
    elif isinstance(value, bool):
        worksheet.write_boolean(row, column, value, formats["text"])
    elif isinstance(value, (int, float)):
        worksheet.write_number(row, column, value, formats["number"])
    else:
        worksheet.write(
            row,
            column,
            str(value),
            formats["wrapped"] if wrapped else formats["text"],
        )


def _configure_sheet(
    worksheet: xlsxwriter.worksheet.Worksheet,
    title: str,
    headers: list[str],
    widths: list[float],
    formats: dict[str, Any],
    row_count: int,
) -> None:
    last_column = len(headers) - 1
    worksheet.hide_gridlines(2)
    worksheet.set_landscape()
    worksheet.fit_to_pages(1, 0)
    worksheet.set_margins(0.3, 0.3, 0.5, 0.5)
    worksheet.merge_range(0, 0, 0, last_column, title, formats["title"])
    worksheet.set_row(0, 27)
    worksheet.set_row(1, 8)
    worksheet.set_row(2, 32)
    worksheet.freeze_panes(3, 0)
    worksheet.autofilter(2, 0, max(2, row_count + 2), last_column)
    for index, width in enumerate(widths):
        worksheet.set_column(index, index, width)
    for index, header in enumerate(headers):
        worksheet.write(2, index, header, formats["header"])


def _write_summary(
    workbook: xlsxwriter.Workbook,
    result: dict[str, Any],
    formats: dict[str, Any],
) -> None:
    worksheet = workbook.add_worksheet("Summary")
    source = result.get("source", {})
    quality = result.get("quality", {})

    worksheet.hide_gridlines(2)
    worksheet.set_column("A:A", 32)
    worksheet.set_column("B:B", 100)
    worksheet.merge_range("A1:B1", "Datasheet Extraction", formats["title"])
    worksheet.set_row(0, 27)

    summary_rows = [
        ("Source file", source.get("file")),
        ("Generated at", result.get("generated_at")),
        ("Quality status", quality.get("status")),
        ("Absolute Maximum Ratings", quality.get("absolute_rating_count")),
        (
            "DC Electrical Characteristics",
            quality.get("dc_characteristic_count"),
        ),
        ("Source pages", source.get("page_count")),
    ]
    for row, (label, value) in enumerate(summary_rows, start=1):
        worksheet.write(row, 0, label, formats["label"])
        _write_value(worksheet, row, 1, value, formats)

    worksheet.set_row(7, 8)
    worksheet.write(8, 0, "Quality messages", formats["header"])
    worksheet.write(8, 1, "Details", formats["header"])

    messages = [
        ("Warning", warning.get("message"))
        for warning in quality.get("warnings", [])
    ] + [
        ("Error", error.get("message")) for error in quality.get("errors", [])
    ]
    if messages:
        for row, (kind, message) in enumerate(messages, start=9):
            worksheet.write(row, 0, kind, formats["warning_label"])
            worksheet.write(row, 1, message or "", formats["warning"])
            worksheet.set_row(row, 30)
    else:
        worksheet.write(9, 0, "OK", formats["text"])
        worksheet.write(9, 1, "No warnings or errors.", formats["wrapped"])
    worksheet.freeze_panes(1, 0)


def _write_table_sheet(
    workbook: xlsxwriter.Workbook,
    name: str,
    title: str,
    headers: list[str],
    rows: list[list[Any]],
    widths: list[float],
    wrapped_columns: set[int],
    formats: dict[str, Any],
) -> None:
    worksheet = workbook.add_worksheet(name)
    _configure_sheet(
        worksheet, title, headers, widths, formats, len(rows)
    )
    for row_index, values in enumerate(rows, start=3):
        for column_index, value in enumerate(values):
            _write_value(
                worksheet,
                row_index,
                column_index,
                value,
                formats,
                column_index in wrapped_columns,
            )
        worksheet.set_row(row_index, 34)


def _absolute_rows(result: dict[str, Any]) -> list[list[Any]]:
    rows: list[list[Any]] = []
    for item in result.get("absolute_maximum_ratings", {}).get("items", []):
        limits = item.get("limits", {})
        unit = item.get("unit") or {}
        rows.append(
            [
                item.get("category"),
                item.get("parameter"),
                ", ".join(item.get("symbols") or []),
                item.get("conditions"),
                *_limit_columns(limits.get("minimum")),
                *_limit_columns(limits.get("typical")),
                *_limit_columns(limits.get("maximum")),
                unit.get("symbol"),
                unit.get("normalized"),
                unit.get("scale_to_si"),
                unit.get("si_unit"),
                item.get("raw_rating"),
                *_source_columns(item.get("source", {})),
            ]
        )
    return rows


def _dc_rows(result: dict[str, Any]) -> list[list[Any]]:
    rows: list[list[Any]] = []
    for item in result.get("dc_electrical_characteristics", {}).get("items", []):
        limits = item.get("limits", {})
        unit = item.get("unit") or {}
        rows.append(
            [
                item.get("category"),
                item.get("parameter"),
                item.get("symbol"),
                item.get("conditions"),
                *_limit_columns(limits.get("minimum")),
                *_limit_columns(limits.get("typical")),
                *_limit_columns(limits.get("maximum")),
                unit.get("symbol"),
                unit.get("normalized"),
                unit.get("scale_to_si"),
                unit.get("si_unit"),
                *_source_columns(item.get("source", {})),
            ]
        )
    return rows


def write_xlsx(output_path: Path, result: dict[str, Any]) -> Path:
    """Write an Excel-compatible workbook atomically next to the PDF."""
    output_path = output_path.resolve()
    temporary_path = output_path.with_suffix(".xlsx.tmp")
    output_path.parent.mkdir(parents=True, exist_ok=True)

    workbook = xlsxwriter.Workbook(
        temporary_path,
        {
            "constant_memory": False,
            "nan_inf_to_errors": True,
        },
    )
    try:
        workbook.set_properties(
            {
                "title": (
                    "Datasheet extraction - "
                    f"{result.get('source', {}).get('file', '')}"
                ),
                "author": "datasheet_extractor.py",
                "comments": "Generated from electronics datasheet PDF",
            }
        )
        formats = _formats(workbook)
        _write_summary(workbook, result, formats)

        absolute_headers = [
            "Category",
            "Parameter",
            "Symbols",
            "Conditions",
            "Min value",
            "Min expression",
            "Min raw",
            "Typ value",
            "Typ expression",
            "Typ raw",
            "Max value",
            "Max expression",
            "Max raw",
            "Unit",
            "Normalized unit",
            "Scale to SI",
            "SI unit",
            "Raw rating",
            "Page",
            "Table",
            "Row",
        ]
        _write_table_sheet(
            workbook,
            "Absolute Maximum",
            "Absolute Maximum Ratings",
            absolute_headers,
            _absolute_rows(result),
            [
                24, 38, 28, 50, 12, 28, 20, 12, 28, 20, 12, 32, 20,
                12, 18, 12, 12, 48, 8, 8, 8,
            ],
            {0, 1, 2, 3, 5, 6, 8, 9, 11, 12, 17},
            formats,
        )

        dc_headers = [
            "Category",
            "Parameter",
            "Symbol",
            "Conditions",
            "Min value",
            "Min expression",
            "Min raw",
            "Typ value",
            "Typ expression",
            "Typ raw",
            "Max value",
            "Max expression",
            "Max raw",
            "Unit",
            "Normalized unit",
            "Scale to SI",
            "SI unit",
            "Page",
            "Table",
            "Row",
        ]
        _write_table_sheet(
            workbook,
            "DC Characteristics",
            "DC Electrical Characteristics",
            dc_headers,
            _dc_rows(result),
            [
                28, 42, 24, 65, 12, 30, 20, 12, 30, 20, 12, 30, 20,
                12, 18, 12, 12, 8, 8, 8,
            ],
            {0, 1, 2, 3, 5, 6, 8, 9, 11, 12},
            formats,
        )
    finally:
        workbook.close()

    temporary_path.replace(output_path)
    return output_path
