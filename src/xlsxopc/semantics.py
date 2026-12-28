"""Optional semantic interpretation of physical XLSX cell values.

The physical cell catalog remains authoritative. This module adds typed views
without changing or replacing the original XML value, formula, or style id.
"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
import posixpath
import re
import xml.etree.ElementTree as ET
import zipfile
from typing import Any

from .package_catalog import (
    XlsxCatalogError,
    _open_zip,
    _relationship_target,
    _validate_package,
    _workbook_and_shared_strings_parts,
)


@dataclass(frozen=True)
class ExcelNumberFormat:
    format_id: int
    format_code: str | None
    kind: str


@dataclass(frozen=True)
class ExcelTypedValue:
    """Typed interpretation plus the unchanged physical cell representation."""

    logical_type: str
    value: Any
    raw_value: str | None
    formula: str | None
    formula_attributes: dict[str, str]
    style_id: int | None
    number_format: str | None
    number_format_id: int | None
    diagnostic: str | None = None


_BUILTIN_DATE_IDS = frozenset({
    14, 15, 16, 17, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 50, 51, 52,
    53, 54, 55, 56, 57, 58,
})
_BUILTIN_TIME_IDS = frozenset({18, 19, 20, 21, 45, 47})
_BUILTIN_DATETIME_IDS = frozenset({22})
_BUILTIN_DURATION_IDS = frozenset({46})


def classify_excel_number_format(format_code: str | None, format_id: int | None = None) -> str:
    """Classify a number format as number/date/time/datetime/duration.

    This is a deliberately conservative classifier. Ambiguous custom formats,
    such as a plain two-letter month/minute format, remain numeric rather than
    being guessed as a date or time.
    """
    if format_id in _BUILTIN_DURATION_IDS:
        return "duration"
    if format_id in _BUILTIN_DATETIME_IDS:
        return "datetime"
    if format_id in _BUILTIN_DATE_IDS:
        return "date"
    if format_id in _BUILTIN_TIME_IDS:
        return "time"
    if not format_code:
        return "number"

    code = format_code
    elapsed = re.findall(r"\[([hms]+)\]", code, flags=re.IGNORECASE)
    if elapsed:
        return "duration"

    # Remove literals, escaped characters, fill/spacing directives and
    # bracketed colors/conditions/locales before examining date/time tokens.
    code = re.sub(r'"(?:[^"]|"")*"', "", code)
    code = re.sub(r"\\.", "", code)
    code = re.sub(r"_.", "", code)
    code = re.sub(r"\*.", "", code)
    code = re.sub(r"\[[^\]]*\]", "", code)
    lower = code.casefold()

    has_date = bool(re.search(r"[yd]", lower) or re.search(r"m{3,4}", lower))
    has_time = bool(re.search(r"[hs]", lower) or "am/pm" in lower or "a/p" in lower)
    if has_date and has_time:
        return "datetime"
    if has_date:
        return "date"
    if has_time:
        return "time"
    return "number"


def _read_xml_part(package: zipfile.ZipFile, names: set[str], part: str, limit: int) -> ET.Element | None:
    if part not in names:
        return None
    info = package.getinfo(part)
    if info.file_size > limit:
        raise XlsxCatalogError(
            f"XML part exceeds max_xml_size ({part}: {info.file_size} > {limit} bytes)"
        )
    try:
        return ET.fromstring(package.read(info))
    except (ET.ParseError, KeyError, OSError, RuntimeError, zipfile.BadZipFile) as exc:
        raise XlsxCatalogError(f"invalid XML part: {part}") from exc


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _find_child(node: ET.Element | None, name: str) -> ET.Element | None:
    if node is None:
        return None
    return next((item for item in node if _local(item.tag) == name), None)


def _styles_part(
    package: zipfile.ZipFile, names: set[str], workbook_part: str, max_xml_size: int
) -> str | None:
    rels_part = posixpath.join(
        posixpath.dirname(workbook_part),
        "_rels",
        posixpath.basename(workbook_part) + ".rels",
    )
    root = _read_xml_part(package, names, rels_part, max_xml_size)
    if root is not None:
        for node in root:
            if _local(node.tag) != "Relationship":
                continue
            if not (node.get("Type") or "").endswith("/styles"):
                continue
            if node.get("TargetMode", "").casefold() == "external":
                continue
            target = node.get("Target")
            if target is None:
                continue
            resolved = _relationship_target(workbook_part, target)
            if resolved is not None:
                return resolved
    fallback = "xl/styles.xml"
    return fallback if fallback in names else None


@dataclass(frozen=True)
class ExcelSemanticsContext:
    """Workbook-level date system and cell-style number format catalog."""

    date_system: str
    number_formats_by_style: tuple[ExcelNumberFormat, ...]

    @classmethod
    def from_xlsx(
        cls,
        source: Any,
        *,
        max_entries: int = 100_000,
        max_total_uncompressed: int = 512 * 1024 * 1024,
        max_xml_size: int = 16 * 1024 * 1024,
    ) -> "ExcelSemanticsContext":
        if not isinstance(max_xml_size, int) or isinstance(max_xml_size, bool) or max_xml_size < 1:
            raise ValueError("max_xml_size must be a positive integer")
        with _open_zip(source) as package:
            _, names, _ = _validate_package(package, max_entries, max_total_uncompressed)
            workbook_part, _ = _workbook_and_shared_strings_parts(
                package, names, max_xml_size=max_xml_size
            )
            workbook = _read_xml_part(package, names, workbook_part, max_xml_size)
            if workbook is None:
                raise XlsxCatalogError(f"workbook part missing: {workbook_part}")

            workbook_properties = _find_child(workbook, "workbookPr")
            date1904 = (
                workbook_properties.get("date1904", "0").casefold()
                if workbook_properties is not None else "0"
            )
            date_system = "1904" if date1904 in {"1", "true", "on"} else "1900"

            styles_part = _styles_part(package, names, workbook_part, max_xml_size)
            styles = (
                _read_xml_part(package, names, styles_part, max_xml_size)
                if styles_part else None
            )
            if styles is None:
                return cls(date_system, ())

            custom_formats: dict[int, str] = {}
            number_formats = _find_child(styles, "numFmts")
            if number_formats is not None:
                for item in number_formats:
                    if _local(item.tag) != "numFmt":
                        continue
                    try:
                        format_id = int(item.get("numFmtId", ""))
                    except ValueError:
                        continue
                    code = item.get("formatCode")
                    if code is not None:
                        custom_formats[format_id] = code

            cell_formats = _find_child(styles, "cellXfs")
            result: list[ExcelNumberFormat] = []
            if cell_formats is not None:
                for xf in cell_formats:
                    if _local(xf.tag) != "xf":
                        continue
                    try:
                        format_id = int(xf.get("numFmtId", "0"))
                    except ValueError:
                        format_id = 0
                    format_code = custom_formats.get(format_id)
                    result.append(ExcelNumberFormat(
                        format_id=format_id,
                        format_code=format_code,
                        kind=classify_excel_number_format(format_code, format_id),
                    ))
            return cls(date_system, tuple(result))

    def number_format_for_style(self, style_id: int | None) -> ExcelNumberFormat | None:
        if style_id is None or style_id < 0 or style_id >= len(self.number_formats_by_style):
            return None
        return self.number_formats_by_style[style_id]

    def interpret_cell(self, cell: Any) -> ExcelTypedValue:
        """Interpret one XlsxCellRecord while preserving its physical fields."""
        cell_type = getattr(cell, "cell_type", None)
        raw = getattr(cell, "value_raw", None)
        text = getattr(cell, "value_text", None)
        formula = getattr(cell, "formula", None)
        attributes = dict(getattr(cell, "formula_attributes", {}) or {})
        style_id = getattr(cell, "style_id", None)
        style = self.number_format_for_style(style_id)
        format_code = style.format_code if style else None

        def result(logical_type: str, value: Any, diagnostic: str | None = None) -> ExcelTypedValue:
            return ExcelTypedValue(
                logical_type=logical_type,
                value=value,
                raw_value=raw if raw is not None else text,
                formula=formula,
                formula_attributes=attributes,
                style_id=style_id,
                number_format=format_code,
                number_format_id=style.format_id if style else None,
                diagnostic=diagnostic,
            )

        if cell_type in {"s", "inlineStr", "str"}:
            if text is None and raw is not None and cell_type == "s":
                return result("null", None, "shared_string_value_unavailable")
            return result("utf8", text)
        if cell_type == "b":
            token = raw if raw is not None else text
            if token in {"0", "1"}:
                return result("bool", token == "1")
            return result("bool", None, "invalid_boolean_cell_value")
        if cell_type == "e":
            return result("error", text if text is not None else raw)
        if cell_type == "d":
            token = text if text is not None else raw
            if token is None:
                return result("null", None)
            try:
                iso = token.replace("Z", "+00:00")
                if "T" in token or " " in token:
                    value = datetime.fromisoformat(iso)
                    logical_type = "timestamp"
                else:
                    value = date.fromisoformat(token)
                    logical_type = "date32"
                return result(logical_type, value)
            except ValueError:
                return result("date", None, "invalid_iso_date_cell_value")

        if raw is None:
            return result("null", None)
        try:
            numeric = Decimal(raw.strip())
        except (AttributeError, InvalidOperation):
            return result("number", None, "invalid_numeric_cell_value")
        if not numeric.is_finite():
            return result("number", None, "non_finite_numeric_cell_value")

        kind = style.kind if style else "number"
        if kind == "number":
            return result("number", numeric)
        if kind == "duration":
            try:
                micros = int((numeric * Decimal(86_400_000_000)).quantize(
                    Decimal("1"), rounding=ROUND_HALF_UP
                ))
                return result("duration", timedelta(microseconds=micros))
            except (OverflowError, ValueError):
                return result("duration", numeric, "duration_out_of_range")

        days = int(numeric.to_integral_value(rounding="ROUND_FLOOR"))
        fractional_day = numeric - Decimal(days)
        if kind == "time":
            fractional_day = numeric % Decimal(1)
            try:
                micros = int((fractional_day * Decimal(86_400_000_000)).quantize(
                    Decimal("1"), rounding=ROUND_HALF_UP
                ))
                micros %= 86_400_000_000
                seconds, microsecond = divmod(micros, 1_000_000)
                hours, seconds = divmod(seconds, 3600)
                minutes, seconds = divmod(seconds, 60)
                return result("time", time(int(hours), int(minutes), int(seconds), int(microsecond)))
            except (OverflowError, ValueError):
                return result("time", numeric, "time_out_of_range")

        if self.date_system == "1900" and days == 60:
            suffix = ""
            if fractional_day:
                micros = int((fractional_day * Decimal(86_400_000_000)).quantize(
                    Decimal("1"), rounding=ROUND_HALF_UP
                ))
                seconds, microsecond = divmod(micros, 1_000_000)
                hours, seconds = divmod(seconds, 3600)
                minutes, seconds = divmod(seconds, 60)
                suffix = f"T{hours:02d}:{minutes:02d}:{seconds:02d}.{microsecond:06d}"
            return result(
                "timestamp" if kind == "datetime" or fractional_day else "date32",
                "1900-02-29" + suffix,
                "excel_1900_leap_day_is_not_a_gregorian_date",
            )

        adjusted_days = days
        if self.date_system == "1900" and days > 60:
            adjusted_days -= 1
        base = date(1904, 1, 1) if self.date_system == "1904" else date(1899, 12, 31)
        try:
            calculated_date = base + timedelta(days=adjusted_days)
            if kind == "date" and not fractional_day:
                return result("date32", calculated_date)
            micros = int((fractional_day * Decimal(86_400_000_000)).quantize(
                Decimal("1"), rounding=ROUND_HALF_UP
            ))
            calculated = datetime.combine(calculated_date, time()) + timedelta(microseconds=micros)
            return result("timestamp", calculated)
        except (OverflowError, ValueError):
            return result("date" if kind == "date" else "timestamp", numeric, "excel_date_serial_out_of_range")


def read_xlsx_semantics_context(
    source: Any,
    *,
    max_entries: int = 100_000,
    max_total_uncompressed: int = 512 * 1024 * 1024,
    max_xml_size: int = 16 * 1024 * 1024,
) -> ExcelSemanticsContext:
    """Read workbook date-system and style semantics for later cell interpretation."""
    return ExcelSemanticsContext.from_xlsx(
        source,
        max_entries=max_entries,
        max_total_uncompressed=max_total_uncompressed,
        max_xml_size=max_xml_size,
    )


def interpret_excel_cell(cell: Any, context: ExcelSemanticsContext) -> ExcelTypedValue:
    """Convenience wrapper for interpreting one physical cell record."""
    if not isinstance(context, ExcelSemanticsContext):
        raise TypeError("context must be an ExcelSemanticsContext")
    return context.interpret_cell(cell)


__all__ = [
    "ExcelNumberFormat", "ExcelSemanticsContext", "ExcelTypedValue",
    "classify_excel_number_format", "interpret_excel_cell",
    "read_xlsx_semantics_context",
]
