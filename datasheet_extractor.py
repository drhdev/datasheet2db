#!/usr/bin/env python3
"""Extract Absolute Maximum Ratings and DC Electrical Characteristics from PDFs.

The extractor is intentionally conservative: it keeps the original cell text,
adds page/row provenance, and emits validation warnings instead of silently
guessing when a value cannot be assigned unambiguously.
"""

from __future__ import annotations

import argparse
import json
import logging
import math
import re
import sys
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Iterable

import pdfplumber

from xlsx_exporter import write_xlsx


SCHEMA_VERSION = "1.0"
LOG_DIR = Path(__file__).resolve().parent / "logs"
LOG_FILE = LOG_DIR / "datasheet_extractor.log"

ABSOLUTE_HEADING_RE = re.compile(
    r"^\s*absolute\s+maximum\s+ratings?(?:\s*\(continued\))?\s*$", re.I
)
DC_HEADING_RE = re.compile(r"\bdc\s+electrical\s+characteristics?\b", re.I)
GENERIC_ELECTRICAL_HEADING_RE = re.compile(
    r"^\s*electrical\s+characteristics?(?:\s*\(continued\))?\s*$", re.I
)
STOP_HEADING_RE = re.compile(
    r"\b(?:ac\s+electrical\s+characteristics?|typical\s+operating\s+"
    r"characteristics?|typical\s+characteristics?)\b",
    re.I,
)
DISCLAIMER_RE = re.compile(r"stresses\s+beyond\s+those\s+listed", re.I)

KNOWN_UNITS = (
    "°C/W",
    "°C",
    "kbps",
    "Mbps",
    "mV",
    "µV",
    "uV",
    "kV",
    "mA",
    "µA",
    "uA",
    "nA",
    "pA",
    "mW",
    "µW",
    "uW",
    "nW",
    "kW",
    "pF",
    "nF",
    "µF",
    "uF",
    "mΩ",
    "kΩ",
    "MΩ",
    "Ω",
    "ms",
    "µs",
    "us",
    "ns",
    "Hz",
    "kHz",
    "MHz",
    "GHz",
    "V",
    "A",
    "W",
    "F",
    "s",
    "%",
)

UNIT_INFO: dict[str, tuple[str, float | None, str | None]] = {
    "V": ("V", 1.0, "V"),
    "mV": ("mV", 1e-3, "V"),
    "µV": ("uV", 1e-6, "V"),
    "uV": ("uV", 1e-6, "V"),
    "kV": ("kV", 1e3, "V"),
    "A": ("A", 1.0, "A"),
    "mA": ("mA", 1e-3, "A"),
    "µA": ("uA", 1e-6, "A"),
    "uA": ("uA", 1e-6, "A"),
    "nA": ("nA", 1e-9, "A"),
    "pA": ("pA", 1e-12, "A"),
    "W": ("W", 1.0, "W"),
    "mW": ("mW", 1e-3, "W"),
    "µW": ("uW", 1e-6, "W"),
    "uW": ("uW", 1e-6, "W"),
    "nW": ("nW", 1e-9, "W"),
    "kW": ("kW", 1e3, "W"),
    "F": ("F", 1.0, "F"),
    "pF": ("pF", 1e-12, "F"),
    "nF": ("nF", 1e-9, "F"),
    "µF": ("uF", 1e-6, "F"),
    "uF": ("uF", 1e-6, "F"),
    "Ω": ("ohm", 1.0, "ohm"),
    "mΩ": ("mohm", 1e-3, "ohm"),
    "kΩ": ("kohm", 1e3, "ohm"),
    "MΩ": ("Mohm", 1e6, "ohm"),
    "s": ("s", 1.0, "s"),
    "ms": ("ms", 1e-3, "s"),
    "µs": ("us", 1e-6, "s"),
    "us": ("us", 1e-6, "s"),
    "ns": ("ns", 1e-9, "s"),
    "Hz": ("Hz", 1.0, "Hz"),
    "kHz": ("kHz", 1e3, "Hz"),
    "MHz": ("MHz", 1e6, "Hz"),
    "GHz": ("GHz", 1e9, "Hz"),
    "kbps": ("kbps", 1e3, "bit/s"),
    "Mbps": ("Mbps", 1e6, "bit/s"),
    "%": ("%", 0.01, "ratio"),
    "°C": ("degC", None, None),
    "°C/W": ("degC/W", None, None),
}


@dataclass
class Issue:
    code: str
    message: str
    page: int | None = None
    section: str | None = None

    def as_dict(self) -> dict[str, Any]:
        result: dict[str, Any] = {"code": self.code, "message": self.message}
        if self.page is not None:
            result["page"] = self.page
        if self.section is not None:
            result["section"] = self.section
        return result


def setup_logging(verbose: bool = False) -> logging.Logger:
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    logger = logging.getLogger("datasheet_extractor")
    logger.setLevel(logging.DEBUG)
    logger.handlers.clear()

    file_handler = logging.FileHandler(LOG_FILE, mode="w", encoding="utf-8")
    file_handler.setLevel(logging.DEBUG)
    file_handler.setFormatter(
        logging.Formatter("%(asctime)s %(levelname)s %(message)s")
    )
    logger.addHandler(file_handler)

    console_handler = logging.StreamHandler()
    console_handler.setLevel(logging.DEBUG if verbose else logging.INFO)
    console_handler.setFormatter(logging.Formatter("%(levelname)s: %(message)s"))
    logger.addHandler(console_handler)
    return logger


def normalize_text(value: str | None) -> str:
    if not value:
        return ""
    text = value.replace("\u00a0", " ").replace("\u2212", "-").replace("\u2013", "-")
    text = text.replace("\u2014", "-").replace("\ufb01", "fi").replace("\ufb02", "fl")
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def normalize_extraction_glyphs(text: str) -> tuple[str, list[str]]:
    """Repair narrowly-scoped, common custom-font extraction substitutions."""
    changes: list[str] = []
    repaired = text

    q_repaired = re.sub(r"(?<![A-Za-z0-9/])Q(?=\s*\d)", "±", repaired)
    if q_repaired != repaired:
        changes.append("Q before a number was interpreted as ±")
        repaired = q_repaired

    p_repaired = re.sub(
        r"(?<=[A-Za-z0-9)])\s+P\s+(?=[+-]?\d)", " ≤ ", repaired
    )
    if p_repaired != repaired:
        changes.append("isolated P between operands was interpreted as ≤")
        repaired = p_repaired

    return repaired, changes


def clean_parameter(value: str | None) -> str:
    return normalize_text(value)


def clean_symbol(value: str | None) -> str | None:
    if not value:
        return None
    symbol = value.replace("\u00a0", " ")
    symbol = re.sub(r"(?<=\w)-\s*\n\s*(?=\w)", "", symbol)
    symbol = re.sub(r"\s*\n\s*", "", symbol)
    symbol = re.sub(r"\s+", " ", symbol).strip()
    return symbol or None


def clean_condition(value: str | None) -> str | None:
    if not value:
        return None
    text, _ = normalize_extraction_glyphs(normalize_text(value))
    return text or None


def unit_object(unit: str | None) -> dict[str, Any] | None:
    if not unit:
        return None
    display = normalize_text(unit).replace("μ", "µ")
    normalized, scale, si_unit = UNIT_INFO.get(display, (display, None, None))
    result: dict[str, Any] = {"symbol": display, "normalized": normalized}
    if scale is not None:
        result["scale_to_si"] = scale
    if si_unit is not None:
        result["si_unit"] = si_unit
    return result


def number_or_none(text: str) -> int | float | None:
    candidate = text.strip().replace(",", "")
    if not re.fullmatch(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)", candidate):
        return None
    value = float(candidate)
    return int(value) if value.is_integer() else value


def normalize_formula(text: str, unit: str | None = None) -> str:
    formula = normalize_text(text)
    formula = formula.replace("×", "*").replace(" x ", " * ")
    formula = formula.replace("≤", "<=").replace("≥", ">=")
    if unit:
        formula = re.sub(
            rf"(?<=\d)\s*{re.escape(unit)}\b", "", formula, flags=re.I
        )
    for known_unit in KNOWN_UNITS:
        formula = re.sub(
            rf"(?<=\d)\s*{re.escape(known_unit)}\b", "", formula, flags=re.I
        )
    formula = re.sub(r"\bthe\s+higher\s+of\s+", "max(", formula, flags=re.I)
    formula = re.sub(r"\bthe\s+lesser\s+of\s+", "min(", formula, flags=re.I)
    if formula.lower().startswith(("max(", "min(")) and not formula.endswith(")"):
        formula += ")"
    formula = re.sub(r"\s+and\s+", ", ", formula, flags=re.I)
    formula = re.sub(r"\s+", " ", formula).strip()
    return formula


def references_in(expression: str) -> list[str]:
    ignored = {"MIN", "MAX", "TYP", "AND", "TO"}
    refs = {
        token
        for token in re.findall(r"\b[A-Z][A-Z0-9_]*(?:/[A-Z0-9_]+)?\b", expression)
        if token not in ignored
    }
    return sorted(refs)


def value_object(raw: str | None, unit: str | None = None) -> dict[str, Any] | None:
    if not raw:
        return None
    cleaned, _ = normalize_extraction_glyphs(normalize_text(raw))
    if not cleaned or cleaned in {"-", "—", "N/A", "NA"}:
        return None
    numeric = number_or_none(cleaned)
    result: dict[str, Any] = {"raw": cleaned}
    if numeric is not None:
        result["value"] = numeric
        return result

    expression = normalize_formula(cleaned, unit)
    numeric_after_unit_removal = number_or_none(expression)
    if numeric_after_unit_removal is not None:
        result["value"] = numeric_after_unit_removal
    else:
        result["expression"] = expression
        refs = references_in(expression)
        if refs:
            result["referenced_symbols"] = refs
    return result


def extract_unit(text: str) -> str | None:
    normalized = normalize_text(text).replace("μ", "µ")
    for unit in sorted(KNOWN_UNITS, key=len, reverse=True):
        if re.search(rf"(?<![A-Za-z]){re.escape(unit)}(?![A-Za-z])", normalized):
            return unit
    return None


def split_top_level_to(text: str) -> tuple[str, str] | None:
    depth = 0
    lower = text.lower()
    for index in range(len(text) - 3):
        char = text[index]
        if char == "(":
            depth += 1
        elif char == ")":
            depth = max(0, depth - 1)
        if depth == 0 and lower[index : index + 4] == " to ":
            return text[:index], text[index + 4 :]
    return None


def _function_expression(text: str, unit: str | None) -> str:
    cleaned = normalize_formula(text, unit)
    higher = re.fullmatch(r"the higher of (.+) and (.+)", normalize_text(text), re.I)
    lesser = re.fullmatch(r"the lesser of (.+) and (.+)", normalize_text(text), re.I)
    if higher:
        return (
            f"max({normalize_formula(higher.group(1), unit)}, "
            f"{normalize_formula(higher.group(2), unit)})"
        )
    if lesser:
        return (
            f"min({normalize_formula(lesser.group(1), unit)}, "
            f"{normalize_formula(lesser.group(2), unit)})"
        )
    return cleaned


def rating_limits(raw_rating: str, explicit_unit: str | None = None) -> tuple[
    dict[str, Any], str | None
]:
    repaired, _ = normalize_extraction_glyphs(normalize_text(raw_rating))
    unit = explicit_unit or extract_unit(repaired)
    without_units = repaired
    for known_unit in sorted(KNOWN_UNITS, key=len, reverse=True):
        without_units = re.sub(
            rf"(?<=\d)\s*{re.escape(known_unit)}\b", "", without_units
        )
    without_units = normalize_text(without_units)

    explicit = re.match(
        r"MIN:\s*(.+?)\s+MAX:\s*(.+)$", without_units, flags=re.I
    )
    if explicit:
        return {
            "minimum": value_object(_function_expression(explicit.group(1), unit), unit),
            "typical": None,
            "maximum": value_object(_function_expression(explicit.group(2), unit), unit),
        }, unit

    plus_minus = re.fullmatch(
        r"(?:±|\+/-)\s*([0-9]+(?:\.[0-9]+)?)", without_units
    )
    if plus_minus:
        magnitude = number_or_none(plus_minus.group(1))
        assert magnitude is not None
        return {
            "minimum": {"raw": f"-{magnitude}", "value": -magnitude},
            "typical": None,
            "maximum": {"raw": f"+{magnitude}", "value": magnitude},
        }, unit

    range_parts = split_top_level_to(without_units)
    if range_parts:
        lower, upper = range_parts
        return {
            "minimum": value_object(_function_expression(lower, unit), unit),
            "typical": None,
            "maximum": value_object(_function_expression(upper, unit), unit),
        }, unit

    single = value_object(_function_expression(without_units, unit), unit)
    return {"minimum": None, "typical": None, "maximum": single}, unit


def text_lines(page: Any) -> list[dict[str, Any]]:
    return page.extract_text_lines(return_chars=False) or []


def find_line(
    page: Any, pattern: re.Pattern[str], after_top: float = -math.inf
) -> dict[str, Any] | None:
    for line in text_lines(page):
        if line["top"] >= after_top and pattern.search(line["text"]):
            return line
    return None


def likely_symbol_label(label: str) -> tuple[list[str], str | None]:
    condition = None
    base = label.strip()
    condition_match = re.fullmatch(r"(.+?)\s*\((.+)\)", base)
    if condition_match:
        base = condition_match.group(1).strip()
        condition = normalize_text(condition_match.group(2))
    pieces = [piece.strip() for piece in base.split(",")]
    if pieces and all(
        re.fullmatch(r"[A-Z][A-Z0-9_]*(?:/[A-Z0-9_]+)?", piece) for piece in pieces
    ):
        return pieces, condition
    return [], condition


def parse_absolute_text_column(
    text: str,
    page_number: int,
    warnings: list[Issue],
) -> tuple[list[dict[str, Any]], list[str]]:
    items: list[dict[str, Any]] = []
    contexts: list[str] = []
    category = "General"
    category_indent = -1
    previous: dict[str, Any] | None = None

    for raw_line in text.splitlines():
        if not raw_line.strip():
            continue
        indent = len(raw_line) - len(raw_line.lstrip())
        stripped = raw_line.strip()
        if ABSOLUTE_HEADING_RE.search(stripped):
            continue
        if DISCLAIMER_RE.search(stripped):
            break
        if stripped.startswith("(") and stripped.endswith(")"):
            contexts.append(normalize_text(stripped))
            continue

        match = re.match(r"^(.*?)\s*\.{3,}\s*(.+)$", stripped)
        if match:
            if category != "General" and indent <= category_indent:
                category = "General"
                category_indent = -1
            label = normalize_text(match.group(1))
            raw_rating, repairs = normalize_extraction_glyphs(
                normalize_text(match.group(2))
            )
            for repair in repairs:
                warnings.append(
                    Issue(
                        "glyph_repair",
                        (
                            f"{repair}. Extracted line={raw_line.strip()!r}; "
                            f"normalized rating={raw_rating!r}."
                        ),
                        page_number,
                        "absolute_maximum_ratings",
                    )
                )
            symbols, label_condition = likely_symbol_label(label)
            limits, unit = rating_limits(raw_rating)
            item = {
                "category": category,
                "parameter": label,
                "symbols": symbols,
                "conditions": label_condition,
                "limits": limits,
                "unit": unit_object(unit),
                "raw_rating": raw_rating,
                "source": {"page": page_number},
            }
            items.append(item)
            previous = item
            continue

        if re.match(r"^(?:MIN|MAX|TYP)\s*:", stripped, re.I) and previous:
            previous["raw_rating"] = normalize_text(
                f"{previous['raw_rating']} {stripped}"
            )
            limits, unit = rating_limits(previous["raw_rating"])
            previous["limits"] = limits
            previous["unit"] = unit_object(unit)
            continue

        if re.search(r"\d", stripped) and previous:
            previous["raw_rating"] = normalize_text(
                f"{previous['raw_rating']} {stripped}"
            )
            limits, unit = rating_limits(previous["raw_rating"])
            previous["limits"] = limits
            previous["unit"] = unit_object(unit)
            warnings.append(
                Issue(
                    "joined_wrapped_rating",
                    f"Wrapped rating line joined to '{previous['parameter']}'.",
                    page_number,
                    "absolute_maximum_ratings",
                )
            )
            continue

        category = normalize_text(stripped)
        category_indent = indent
        previous = None

    return items, contexts


def header_index(header: list[str | None], names: Iterable[str]) -> int | None:
    targets = tuple(name.upper() for name in names)
    for index, cell in enumerate(header):
        normalized = normalize_text(cell).upper()
        if any(target in normalized for target in targets):
            return index
    return None


def parse_absolute_tables(
    page: Any,
    page_number: int,
    section_top: float,
    section_bottom: float,
) -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []
    for table_number, table in enumerate(page.find_tables(), start=1):
        if table.bbox[1] < section_top or table.bbox[3] > section_bottom:
            continue
        data = table.extract()
        if not data:
            continue
        header_row = None
        parameter_index = rating_index = unit_index = None
        for index, row in enumerate(data[:3]):
            parameter_index = header_index(row, ("PARAMETER", "DESCRIPTION"))
            rating_index = header_index(
                row, ("MAXIMUM RATING", "RATING", "LIMIT", "VALUE")
            )
            unit_index = header_index(row, ("UNIT",))
            if parameter_index is not None and rating_index is not None:
                header_row = index
                break
        if header_row is None or parameter_index is None or rating_index is None:
            continue
        for row_number, row in enumerate(data[header_row + 1 :], start=header_row + 2):
            parameter = clean_parameter(row[parameter_index])
            raw_rating = normalize_text(row[rating_index])
            if not parameter or not raw_rating:
                continue
            explicit_unit = (
                normalize_text(row[unit_index])
                if unit_index is not None and unit_index < len(row)
                else None
            )
            limits, unit = rating_limits(raw_rating, explicit_unit or None)
            symbols, condition = likely_symbol_label(parameter)
            items.append(
                {
                    "category": "General",
                    "parameter": parameter,
                    "symbols": symbols,
                    "conditions": condition,
                    "limits": limits,
                    "unit": unit_object(unit),
                    "raw_rating": raw_rating,
                    "source": {
                        "page": page_number,
                        "table": table_number,
                        "row": row_number,
                    },
                }
            )
    return items


def extract_absolute_maximum_ratings(
    pdf: Any, warnings: list[Issue], errors: list[Issue], logger: logging.Logger
) -> dict[str, Any]:
    all_items: list[dict[str, Any]] = []
    pages: list[int] = []
    contexts: list[str] = []

    for page_number, page in enumerate(pdf.pages, start=1):
        heading = find_line(page, ABSOLUTE_HEADING_RE)
        if not heading:
            continue
        pages.append(page_number)
        disclaimer = find_line(page, DISCLAIMER_RE, heading["bottom"])
        section_top = heading["bottom"] + 1
        section_bottom = disclaimer["top"] - 1 if disclaimer else page.height

        table_items = parse_absolute_tables(
            page, page_number, section_top, section_bottom
        )
        if table_items:
            all_items.extend(table_items)
            continue

        left_crop = page.crop((0, section_top, page.width / 2, section_bottom))
        right_crop = page.crop(
            (page.width / 2, section_top, page.width, section_bottom)
        )
        right_text = right_crop.extract_text(layout=True) or ""
        right_has_independent_entries = sum(
            1
            for line in right_text.splitlines()
            if re.match(r"^\s*\S.*?\.{3,}\s*\S", line)
        ) >= 2

        if right_has_independent_entries:
            columns = [
                left_crop.extract_text(layout=True) or "",
                right_text,
            ]
        else:
            columns = [
                page.crop((0, section_top, page.width, section_bottom)).extract_text(
                    layout=True
                )
                or ""
            ]

        for column_text in columns:
            column_items, column_contexts = parse_absolute_text_column(
                column_text, page_number, warnings
            )
            all_items.extend(column_items)
            contexts.extend(column_contexts)

    if not pages:
        errors.append(
            Issue(
                "section_not_found",
                "No 'Absolute Maximum Ratings' heading was found.",
                section="absolute_maximum_ratings",
            )
        )
    elif not all_items:
        errors.append(
            Issue(
                "no_items_extracted",
                "The Absolute Maximum Ratings section was found, but no entries "
                "could be extracted.",
                pages[0],
                "absolute_maximum_ratings",
            )
        )
    logger.info(
        "Absolute Maximum Ratings: %d entries on pages %s",
        len(all_items),
        pages,
    )
    return {"pages": pages, "context": list(dict.fromkeys(contexts)), "items": all_items}


def normalized_header(cell: str | None) -> str:
    return re.sub(r"[^A-Z]+", " ", normalize_text(cell).upper()).strip()


def find_dc_header_row(data: list[list[str | None]]) -> int | None:
    for index, row in enumerate(data[:4]):
        joined = " ".join(normalized_header(cell) for cell in row)
        if (
            "PARAMETER" in joined
            and "UNIT" in joined
            and any(name in joined for name in ("MIN", "TYP", "MAX"))
        ):
            return index
    return None


def role_indices(header: list[str | None]) -> dict[str, Any]:
    roles: dict[str, Any] = {
        "parameter": None,
        "symbol": None,
        "unit": None,
        "minimum": None,
        "typical": None,
        "maximum": None,
        "combined_values": None,
    }
    for index, cell in enumerate(header):
        normalized = normalized_header(cell)
        labels = set(normalized.split())
        if "PARAMETER" in labels or "DESCRIPTION" in labels:
            roles["parameter"] = index
        elif "SYMBOL" in labels:
            roles["symbol"] = index
        elif "UNIT" in labels or "UNITS" in labels:
            roles["unit"] = index

        value_labels = labels.intersection({"MIN", "TYP", "TYPICAL", "MAX"})
        if len(value_labels) >= 2:
            roles["combined_values"] = index
        elif value_labels == {"MIN"}:
            roles["minimum"] = index
        elif value_labels.intersection({"TYP", "TYPICAL"}):
            roles["typical"] = index
        elif value_labels == {"MAX"}:
            roles["maximum"] = index
    return roles


def row_y_bounds(row: Any) -> tuple[float, float] | None:
    cells = [cell for cell in row.cells if cell is not None]
    if not cells:
        return None
    return min(cell[1] for cell in cells), max(cell[3] for cell in cells)


def crop_value_text(page: Any, bbox: tuple[float, float, float, float]) -> str:
    """Reconstruct a value while attaching PDF subscript glyphs to their base."""
    x0, top, x1, bottom = bbox
    if x1 <= x0 or bottom <= top:
        return ""
    words = page.crop((x0 + 0.3, top + 0.2, x1 - 0.3, bottom - 0.2)).extract_words(
        x_tolerance=1, y_tolerance=2
    )
    if not words:
        return ""

    working = [dict(word) for word in words]
    heights = sorted(float(word["height"]) for word in working)
    median_height = heights[len(heights) // 2]
    consumed: set[int] = set()

    for script_index, script in enumerate(working):
        if float(script["height"]) >= median_height - 0.4:
            continue
        candidates: list[tuple[float, int]] = []
        for base_index, base in enumerate(working):
            if base_index == script_index or base_index in consumed:
                continue
            if float(base["height"]) <= float(script["height"]) + 0.4:
                continue
            horizontal_gap = abs(float(script["x0"]) - float(base["x1"]))
            vertical_overlap = min(
                float(script["bottom"]), float(base["bottom"])
            ) - max(float(script["top"]), float(base["top"]))
            if horizontal_gap <= 1.5 and vertical_overlap > 0:
                candidates.append((horizontal_gap, base_index))
        if candidates:
            _, base_index = min(candidates)
            working[base_index]["text"] = (
                str(working[base_index]["text"]) + str(script["text"])
            )
            working[base_index]["x1"] = max(
                float(working[base_index]["x1"]), float(script["x1"])
            )
            working[base_index]["bottom"] = max(
                float(working[base_index]["bottom"]), float(script["bottom"])
            )
            consumed.add(script_index)

    remaining = [
        word for index, word in enumerate(working) if index not in consumed
    ]
    remaining.sort(key=lambda word: (round(float(word["top"]) / 3), float(word["x0"])))
    return normalize_text(" ".join(str(word["text"]) for word in remaining))


def combined_value_boundaries(
    page: Any, header_cell: tuple[float, float, float, float]
) -> tuple[float, float, float, float]:
    x0, top, x1, bottom = header_cell
    words = page.crop((x0, top, x1, bottom)).extract_words(
        x_tolerance=1, y_tolerance=2
    )
    centers: dict[str, float] = {}
    for word in words:
        label = word["text"].upper()
        if label in {"MIN", "TYP", "TYPICAL", "MAX"}:
            normalized = "TYP" if label == "TYPICAL" else label
            centers[normalized] = (word["x0"] + word["x1"]) / 2
    if {"MIN", "TYP", "MAX"}.issubset(centers):
        edge_one = (centers["MIN"] + centers["TYP"]) / 2
        edge_two = (centers["TYP"] + centers["MAX"]) / 2
        return x0, edge_one, edge_two, x1
    third = (x1 - x0) / 3
    return x0, x0 + third, x0 + 2 * third, x1


def values_from_row(
    page: Any,
    table: Any,
    row_index: int,
    roles: dict[str, Any],
    boundaries: tuple[float, float, float, float] | None,
) -> dict[str, str]:
    data = table.extract()
    row_data = data[row_index]
    values = {"minimum": "", "typical": "", "maximum": ""}
    combined_index = roles["combined_values"]
    if combined_index is not None and boundaries is not None:
        value_cell = table.rows[row_index].cells[combined_index]
        y_bounds = (
            (value_cell[1], value_cell[3])
            if value_cell is not None
            else row_y_bounds(table.rows[row_index])
        )
        if not y_bounds:
            return values
        top, bottom = y_bounds
        x0, x1, x2, x3 = boundaries
        values["minimum"] = crop_value_text(page, (x0, top, x1, bottom))
        values["typical"] = crop_value_text(page, (x1, top, x2, bottom))
        values["maximum"] = crop_value_text(page, (x2, top, x3, bottom))
        return values

    for role in ("minimum", "typical", "maximum"):
        index = roles[role]
        if index is not None and index < len(row_data):
            values[role] = normalize_text(row_data[index])
    return values


def table_conditions_indices(
    header: list[str | None], roles: dict[str, Any]
) -> list[int]:
    excluded = {
        value
        for value in roles.values()
        if isinstance(value, int)
    }
    explicit = [
        index
        for index, cell in enumerate(header)
        if any(
            word in normalized_header(cell)
            for word in ("CONDITION", "TEST CONDITION", "NOTES")
        )
    ]
    if explicit:
        first_value = min(
            (
                index
                for key, index in roles.items()
                if key
                in {"minimum", "typical", "maximum", "combined_values"}
                and isinstance(index, int)
            ),
            default=len(header),
        )
        start = min(explicit)
        return [
            index
            for index in range(start, first_value)
            if index not in excluded
        ]

    symbol_index = roles["symbol"]
    first_value = min(
        (
            index
            for key, index in roles.items()
            if key in {"minimum", "typical", "maximum", "combined_values"}
            and isinstance(index, int)
        ),
        default=len(header),
    )
    start = (symbol_index + 1) if isinstance(symbol_index, int) else 1
    return [
        index for index in range(start, first_value) if index not in excluded
    ]


def is_category_row(
    parameter: str,
    symbol: str | None,
    conditions: str | None,
    values: dict[str, str],
    unit: str | None,
) -> bool:
    if not parameter or symbol or conditions or unit or any(values.values()):
        return False
    letters = re.sub(r"[^A-Za-z]+", "", parameter)
    return bool(letters) and (
        parameter.upper() == parameter or len(parameter.split()) <= 5
    )


def parse_dc_table(
    page: Any,
    page_number: int,
    table: Any,
    table_number: int,
    warnings: list[Issue],
    initial_category: str = "General",
) -> tuple[list[dict[str, Any]], str]:
    data = table.extract()
    header_row = find_dc_header_row(data)
    if header_row is None:
        return [], initial_category
    header = data[header_row]
    roles = role_indices(header)
    if roles["parameter"] is None or roles["unit"] is None:
        return [], initial_category

    boundaries = None
    combined_index = roles["combined_values"]
    if combined_index is not None:
        header_cell = table.rows[header_row].cells[combined_index]
        if header_cell is not None:
            boundaries = combined_value_boundaries(page, header_cell)

    condition_indices = table_conditions_indices(header, roles)
    category = initial_category
    previous_parameter: str | None = None
    previous_symbol: str | None = None
    previous_unit: str | None = None
    items: list[dict[str, Any]] = []

    for row_index in range(header_row + 1, len(data)):
        row = data[row_index]
        parameter_index = roles["parameter"]
        symbol_index = roles["symbol"]
        unit_index = roles["unit"]
        parameter_raw = (
            row[parameter_index] if parameter_index is not None else None
        )
        symbol_raw = row[symbol_index] if symbol_index is not None else None
        unit_raw = row[unit_index] if unit_index is not None else None
        values = values_from_row(
            page, table, row_index, roles, boundaries
        )
        condition_parts = [
            normalize_text(row[index])
            for index in condition_indices
            if index < len(row) and normalize_text(row[index])
        ]
        conditions = clean_condition("; ".join(condition_parts)) if condition_parts else None
        parameter = clean_parameter(parameter_raw)
        symbol = clean_symbol(symbol_raw)
        unit = normalize_text(unit_raw) or None

        if is_category_row(parameter, symbol, conditions, values, unit):
            category = parameter
            previous_parameter = previous_symbol = previous_unit = None
            continue

        continuation = not parameter
        if continuation:
            parameter = previous_parameter or ""
            symbol = previous_symbol
            unit = unit or previous_unit

        if not parameter:
            warnings.append(
                Issue(
                    "unassigned_dc_row",
                    f"Skipped table {table_number}, row {row_index + 1}: "
                    "no parameter could be assigned.",
                    page_number,
                    "dc_electrical_characteristics",
                )
            )
            continue

        if not continuation:
            previous_parameter = parameter
            previous_symbol = symbol
            previous_unit = unit

        limits = {
            "minimum": value_object(values["minimum"], unit),
            "typical": value_object(values["typical"], unit),
            "maximum": value_object(values["maximum"], unit),
        }
        if not any(limits.values()):
            warnings.append(
                Issue(
                    "dc_row_without_value",
                    f"'{parameter}' has no MIN/TYP/MAX value and was skipped.",
                    page_number,
                    "dc_electrical_characteristics",
                )
            )
            continue

        items.append(
            {
                "category": category,
                "parameter": parameter,
                "symbol": symbol,
                "conditions": conditions,
                "limits": limits,
                "unit": unit_object(unit),
                "source": {
                    "page": page_number,
                    "table": table_number,
                    "row": row_index + 1,
                },
            }
        )
    return items, category


def page_dc_region(page: Any, explicit_dc_exists: bool) -> tuple[float, float] | None:
    lines = text_lines(page)
    headings = [
        line
        for line in lines
        if DC_HEADING_RE.search(line["text"])
        or (
            not explicit_dc_exists
            and GENERIC_ELECTRICAL_HEADING_RE.match(line["text"])
        )
    ]
    if not headings:
        return None
    heading = headings[0]
    stop_candidates = [
        line["top"]
        for line in lines
        if line["top"] > heading["bottom"] and STOP_HEADING_RE.search(line["text"])
    ]
    bottom = min(stop_candidates) - 1 if stop_candidates else page.height
    return heading["bottom"] + 1, bottom


def section_context(page: Any, top: float, first_table_top: float) -> str | None:
    if first_table_top <= top:
        return None
    text = page.crop((0, top, page.width, first_table_top)).extract_text() or ""
    cleaned = normalize_text(text)
    return cleaned or None


def extract_dc_characteristics(
    pdf: Any, warnings: list[Issue], errors: list[Issue], logger: logging.Logger
) -> dict[str, Any]:
    explicit_dc_exists = any(
        DC_HEADING_RE.search(page.extract_text() or "") for page in pdf.pages
    )
    all_items: list[dict[str, Any]] = []
    pages: list[int] = []
    contexts: list[str] = []
    current_category = "General"

    for page_number, page in enumerate(pdf.pages, start=1):
        region = page_dc_region(page, explicit_dc_exists)
        if not region:
            continue
        top, bottom = region
        tables = [
            table
            for table in page.find_tables()
            if table.bbox[1] >= top - 2 and table.bbox[3] <= bottom + 2
        ]
        parsed_on_page = 0
        for table_number, table in enumerate(tables, start=1):
            items, current_category = parse_dc_table(
                page,
                page_number,
                table,
                table_number,
                warnings,
                current_category,
            )
            if items:
                all_items.extend(items)
                parsed_on_page += len(items)
        if parsed_on_page:
            pages.append(page_number)
            first_top = min(table.bbox[1] for table in tables)
            context = section_context(page, top, first_top)
            if context:
                contexts.append(context)

    if not pages:
        errors.append(
            Issue(
                "section_not_found",
                "No parseable DC Electrical Characteristics table was found.",
                section="dc_electrical_characteristics",
            )
        )
    logger.info(
        "DC Electrical Characteristics: %d entries on pages %s",
        len(all_items),
        pages,
    )
    return {"pages": pages, "context": list(dict.fromkeys(contexts)), "items": all_items}


def numeric_limit(limit: dict[str, Any] | None) -> float | None:
    if not limit or "value" not in limit:
        return None
    value = limit["value"]
    return float(value) if isinstance(value, (int, float)) else None


def validate_results(
    absolute: dict[str, Any],
    dc: dict[str, Any],
    warnings: list[Issue],
) -> None:
    for item in dc["items"]:
        limits = item["limits"]
        sequence = [
            numeric_limit(limits["minimum"]),
            numeric_limit(limits["typical"]),
            numeric_limit(limits["maximum"]),
        ]
        present = [value for value in sequence if value is not None]
        if len(present) >= 2 and present != sorted(present):
            warnings.append(
                Issue(
                    "non_monotonic_limits",
                    f"Numeric MIN/TYP/MAX order is inconsistent for "
                    f"'{item['parameter']}' ({present}).",
                    item["source"]["page"],
                    "dc_electrical_characteristics",
                )
            )
        if item["unit"] is None:
            warnings.append(
                Issue(
                    "missing_unit",
                    f"No unit was extracted for '{item['parameter']}'.",
                    item["source"]["page"],
                    "dc_electrical_characteristics",
                )
            )

    for item in absolute["items"]:
        if item["unit"] is None:
            warnings.append(
                Issue(
                    "missing_unit",
                    f"No unit was extracted for absolute rating "
                    f"'{item['parameter']}'.",
                    item["source"]["page"],
                    "absolute_maximum_ratings",
                )
            )


def quality_status(warnings: list[Issue], errors: list[Issue]) -> str:
    if errors:
        return "error"
    if warnings:
        return "ok_with_warnings"
    return "ok"


def log_quality_issues(
    warnings: list[Issue],
    errors: list[Issue],
    logger: logging.Logger,
) -> None:
    for warning in warnings:
        logger.warning(
            "Quality warning: code=%s section=%s page=%s message=%s",
            warning.code,
            warning.section or "unknown",
            warning.page if warning.page is not None else "unknown",
            warning.message,
        )
    for error in errors:
        logger.error(
            "Quality error: code=%s section=%s page=%s message=%s",
            error.code,
            error.section or "unknown",
            error.page if error.page is not None else "unknown",
            error.message,
        )


def extract_pdf(pdf_path: Path, logger: logging.Logger) -> dict[str, Any]:
    warnings: list[Issue] = []
    errors: list[Issue] = []
    logger.info("Processing %s", pdf_path)

    with pdfplumber.open(pdf_path) as pdf:
        if not pdf.pages:
            raise ValueError("PDF contains no pages")
        sample_text = "".join((page.extract_text() or "") for page in pdf.pages[:3])
        if len(sample_text.strip()) < 100:
            errors.append(
                Issue(
                    "insufficient_text_layer",
                    "The PDF has too little extractable text. It may be scanned and "
                    "requires OCR before reliable table extraction.",
                )
            )

        absolute = extract_absolute_maximum_ratings(
            pdf, warnings, errors, logger
        )
        dc = extract_dc_characteristics(pdf, warnings, errors, logger)
        validate_results(absolute, dc, warnings)
        log_quality_issues(warnings, errors, logger)

        metadata = {
            str(key).lstrip("/"): normalize_text(str(value))
            for key, value in (pdf.metadata or {}).items()
            if value is not None
        }
        page_count = len(pdf.pages)

    result = {
        "schema_version": SCHEMA_VERSION,
        "source": {
            "file": pdf_path.name,
            "page_count": page_count,
            "metadata": metadata,
        },
        "generated_at": datetime.now(timezone.utc).isoformat(),
        "absolute_maximum_ratings": absolute,
        "dc_electrical_characteristics": dc,
        "quality": {
            "status": quality_status(warnings, errors),
            "absolute_rating_count": len(absolute["items"]),
            "dc_characteristic_count": len(dc["items"]),
            "warnings": [warning.as_dict() for warning in warnings],
            "errors": [error.as_dict() for error in errors],
        },
    }
    logger.info(
        "Finished %s with status=%s, warnings=%d, errors=%d",
        pdf_path.name,
        result["quality"]["status"],
        len(warnings),
        len(errors),
    )
    return result


def input_pdfs(path: Path) -> list[Path]:
    if path.is_file():
        if path.suffix.lower() != ".pdf":
            raise ValueError(f"Input file is not a PDF: {path}")
        return [path]
    if path.is_dir():
        return sorted(
            candidate for candidate in path.iterdir() if candidate.suffix.lower() == ".pdf"
        )
    raise FileNotFoundError(f"Input path does not exist: {path}")


def write_json(pdf_path: Path, result: dict[str, Any], logger: logging.Logger) -> Path:
    output_path = pdf_path.with_suffix(".json")
    temporary_path = output_path.with_suffix(".json.tmp")
    with temporary_path.open("w", encoding="utf-8") as handle:
        json.dump(result, handle, ensure_ascii=False, indent=2)
        handle.write("\n")
    temporary_path.replace(output_path)
    logger.info("Wrote %s", output_path)
    return output_path


def write_outputs(
    pdf_path: Path,
    result: dict[str, Any],
    output_format: str,
    logger: logging.Logger,
) -> list[Path]:
    outputs: list[Path] = []
    if output_format in {"json", "both"}:
        outputs.append(write_json(pdf_path, result, logger))
    if output_format in {"xlsx", "both"}:
        output_path = write_xlsx(pdf_path.with_suffix(".xlsx"), result)
        logger.info("Wrote %s", output_path)
        outputs.append(output_path)
    return outputs


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description=(
            "Extract Absolute Maximum Ratings and DC Electrical Characteristics "
            "from electronics datasheet PDFs."
        )
    )
    parser.add_argument(
        "input",
        nargs="?",
        default="data",
        type=Path,
        help="PDF file or directory containing PDFs (default: data)",
    )
    parser.add_argument(
        "--verbose", action="store_true", help="Show debug information on stderr"
    )
    parser.add_argument(
        "--format",
        dest="output_format",
        choices=("json", "xlsx", "both"),
        default="json",
        help=(
            "Output format: json (default), xlsx, or both. "
            "Excel output uses the modern .xlsx format."
        ),
    )
    parser.add_argument(
        "--xlsx",
        action="store_const",
        const="both",
        dest="output_format",
        help="Shortcut for --format both.",
    )
    return parser


def main() -> int:
    args = build_parser().parse_args()
    logger = setup_logging(args.verbose)
    try:
        pdfs = input_pdfs(args.input)
        if not pdfs:
            logger.error("No PDF files found in %s", args.input)
            return 2
        failed = False
        for pdf_path in pdfs:
            try:
                result = extract_pdf(pdf_path.resolve(), logger)
                outputs = write_outputs(
                    pdf_path.resolve(), result, args.output_format, logger
                )
                for output in outputs:
                    print(output)
                failed = failed or result["quality"]["status"] == "error"
            except Exception:
                logger.exception("Failed to process %s", pdf_path)
                failed = True
        return 1 if failed else 0
    except (OSError, ValueError) as exc:
        logger.error("%s", exc)
        return 2


if __name__ == "__main__":
    sys.exit(main())
