"""Generate a self-contained Italian daily energy-market report from Excel inputs."""

from __future__ import annotations

import argparse
import base64
import html
import json
import logging
import math
import os
import re
import sys
from dataclasses import dataclass, replace
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Iterable, Sequence

from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl import load_workbook
from openpyxl.utils.cell import column_index_from_string, coordinate_from_string
from openpyxl.utils.datetime import WINDOWS_EPOCH, from_excel
from pyxlsb import open_workbook as open_xlsb_workbook


PROJECT_DIR_NAME = "Report ENMA Market Monitor"
MARKET_WORKBOOK = "BBG_Connector_for_ENMA_Market_Monitor.xlsb"
COMMENTS_WORKBOOK = "Comments.xlsx"
LOGO_FILE = Path("images") / "logo_plenitude_RGB_Oriz_Color.svg"
MAP_BOUNDARIES_FILE = Path("images") / "europe_map_boundaries.json"
OUTPUT_DIR = "daily_reports"
ENV_PROJECT_ROOT = "ENMA_REPORT_ROOT"
PROJECT_ROOT_CONFIG = ".enma-project-root"
DEFAULT_MA_WINDOW = 20
DEFAULT_BOLLINGER_STD = 2.0
DISCLAIMER_TEXT = (
    "Contenuti informativi interni; non costituiscono raccomandazioni di investimento "
    "né impegni commerciali. Verificare le fonti e le condizioni di mercato prima "
    "di assumere decisioni."
)

REQUIRED_SHEETS = (
    "EURUSD", "Brent", "JKM_M2", "EUA", "PSV_M1", "PSV_Y1", "TTF_M1", "TTF_Y1", "IT_Q1",
    "IT_Q2", "IT_Y1", "PowerSpot_tab", "PowerSpot_hist", "PowerFWD_tab", "GasFWD_tab", "Weather",
    "Ec_Calendar_Filtered", "GIE_storage",
)
UNITS = {"eurusd": "USD/EUR", "brent": "$/b", "jkm": "$/MMBtu", "eua": "€/t CO2", "gas": "€/MWh", "power": "€/MWh"}
MONTSERRAT_FONT_FILES = (
    ("400", "Montserrat-Regular.ttf"),
    ("500 600", "Montserrat-Medium.ttf"),
    ("700", "Montserrat-Bold.ttf"),
    ("800", "Montserrat-ExtraBold.ttf"),
)
KPI_SHEET_MAP = (
    ("Brent M+2", "Brent", "brent"),
    ("JKM M+2", "JKM_M2", "jkm"),
    ("TTF M+1", "TTF_M1", "gas"),
    ("TTF Y+1", "TTF_Y1", "gas"),
    ("PSV M+1", "PSV_M1", "gas"),
    ("PSV Y+1", "PSV_Y1", "gas"),
    ("EUR/USD", "EURUSD", "eurusd"),
    ("Italy baseload Q+1", "IT_Q1", "power"),
    ("Italy baseload Q+2", "IT_Q2", "power"),
    ("Italy baseload Y+1", "IT_Y1", "power"),
)
SPOT_COUNTRIES = (
    ("IT", "Italia", "PUN"), ("FR", "Francia", "FR"), ("ES", "Spagna", "ES"),
    ("DE", "Germania", "DE"), ("CH", "Svizzera", "CH"), ("AT", "Austria", "AT"),
)
MONTHS_IT = ("gennaio", "febbraio", "marzo", "aprile", "maggio", "giugno", "luglio", "agosto", "settembre", "ottobre", "novembre", "dicembre")
WEEKDAYS_IT = ("lunedì", "martedì", "mercoledì", "giovedì", "venerdì", "sabato", "domenica")
COUNTRY_NAMES_IT = {
    "italy": "Italia", "germany": "Germania", "united states": "Stati Uniti",
    "united kingdom": "Regno Unito", "euro area": "Area Euro", "euro zone": "Area Euro",
    "france": "Francia", "spain": "Spagna", "japan": "Giappone", "switzerland": "Svizzera",
    "china": "Cina", "canada": "Canada", "australia": "Australia", "new zealand": "Nuova Zelanda",
    "brazil": "Brasile", "mexico": "Messico", "india": "India", "south korea": "Corea del Sud",
    "norway": "Norvegia", "sweden": "Svezia", "turkey": "Turchia",
}
COUNTRY_CODES = {
    "italy": "IT", "germany": "DE", "united states": "US", "united kingdom": "GB",
    "france": "FR", "spain": "ES", "euro area": "EU", "euro zone": "EU",
    "japan": "JP", "switzerland": "CH", "china": "CN", "canada": "CA",
    "australia": "AU", "new zealand": "NZ", "brazil": "BR", "mexico": "MX",
    "india": "IN", "south korea": "KR", "norway": "NO", "sweden": "SE", "turkey": "TR",
}
LOGGER = logging.getLogger("enma_market_report")


class ReportError(RuntimeError):
    """An actionable input or report-generation error."""


@dataclass(frozen=True)
class Observation:
    day: date
    value: float


@dataclass(frozen=True)
class ForwardQuote:
    commodity: str
    market: str
    ticker: str
    description: str
    delivery: str
    delivery_order: date
    day: date | None
    value: float
    unit: str
    previous_day: date | None = None
    previous_value: float | None = None


@dataclass(frozen=True)
class XlsbCell:
    value: Any


class XlsbWorksheet:
    def __init__(self, worksheet: Any) -> None:
        self._rows = list(worksheet.rows(sparse=False))
        worksheet.close()
        self.max_row = len(self._rows)
        self.max_column = max((len(row) for row in self._rows), default=0)

    def _value(self, row: int, column: int) -> Any:
        if row < 0 or row >= self.max_row or column < 0 or column >= len(self._rows[row]):
            return None
        cell = self._rows[row][column]
        return cell.v if cell is not None else None

    def cell(self, row: int, column: int) -> XlsbCell:
        return XlsbCell(self._value(row - 1, column - 1))

    def __getitem__(self, coordinate: str) -> XlsbCell:
        column, row = coordinate_from_string(coordinate)
        return self.cell(row, column_index_from_string(column))

    def iter_rows(
        self,
        min_row: int = 1,
        max_row: int | None = None,
        min_col: int = 1,
        max_col: int | None = None,
        values_only: bool = False,
    ) -> Iterable[tuple[Any, ...]]:
        row_end = self.max_row if max_row is None else min(max_row, self.max_row)
        column_end = self.max_column if max_col is None else max_col
        for row_index in range(min_row - 1, row_end):
            values = tuple(self._value(row_index, col - 1) for col in range(min_col, column_end + 1))
            yield values if values_only else tuple(XlsbCell(value) for value in values)


class XlsbWorkbook:
    def __init__(self, path: Path) -> None:
        self._workbook = open_xlsb_workbook(path)
        self.sheetnames = list(self._workbook.sheets)
        self.epoch = WINDOWS_EPOCH
        self._worksheets: dict[str, XlsbWorksheet] = {}

    def __getitem__(self, sheet_name: str) -> XlsbWorksheet:
        if sheet_name not in self._worksheets:
            self._worksheets[sheet_name] = XlsbWorksheet(self._workbook.get_sheet(sheet_name))
        return self._worksheets[sheet_name]

    def close(self) -> None:
        self._workbook.close()


def load_market_workbook(path: Path) -> Any:
    if path.suffix.casefold() == ".xlsb":
        return XlsbWorkbook(path)
    return load_workbook(path, data_only=True, read_only=True)


def configure_logging() -> None:
    class JsonFormatter(logging.Formatter):
        def format(self, record: logging.LogRecord) -> str:
            return json.dumps(
                {
                    "time": datetime.now().astimezone().isoformat(timespec="seconds"),
                    "level": record.levelname,
                    "message": record.getMessage(),
                },
                ensure_ascii=False,
            )

    handler = logging.StreamHandler()
    handler.setFormatter(JsonFormatter())
    LOGGER.handlers.clear()
    LOGGER.addHandler(handler)
    LOGGER.setLevel(logging.INFO)


def validate_project_root(root: Path) -> tuple[bool, list[str]]:
    required: tuple[str | Path, ...] = (
        MARKET_WORKBOOK, COMMENTS_WORKBOOK, LOGO_FILE, MAP_BOUNDARIES_FILE
    )
    missing = [Path(item).as_posix() for item in required if not (root / item).is_file()]
    return not missing, missing


def discover_project_root(explicit_root: Path | None) -> Path:
    configured = explicit_root
    if configured is None:
        env_value = os.environ.get(ENV_PROJECT_ROOT)
        configured = Path(env_value).expanduser() if env_value else None
    config_path = Path(__file__).resolve().parent / PROJECT_ROOT_CONFIG
    if configured is not None:
        candidate = configured.expanduser().resolve()
        valid, missing = validate_project_root(candidate)
        if not valid:
            raise ReportError(f"Project root '{candidate}' is missing: {', '.join(missing)}")
        try:
            config_path.write_text(str(candidate), encoding="utf-8")
        except OSError:
            pass
        return candidate

    try:
        saved_value = config_path.read_text(encoding="utf-8").strip()
    except (OSError, UnicodeError):
        saved_value = ""
    if saved_value:
        saved_root = Path(saved_value).expanduser().resolve()
        if validate_project_root(saved_root)[0]:
            return saved_root

    candidates: set[Path] = set()
    for start in (Path(__file__).resolve().parent, Path.cwd().resolve()):
        for parent in (start, *start.parents):
            if validate_project_root(parent)[0]:
                candidates.add(parent)

    profile = Path.home()
    likely_roots = (
        profile / "Eni", profile / "OneDrive", profile / "OneDrive - Eni",
        profile / "OneDrive - Eni S.p.A.", profile / "Documents",
    )
    skipped = {".git", ".venv", "AppData", "$Recycle.Bin", "node_modules", "Windows"}
    for search_root in (item for item in likely_roots if item.is_dir()):
        for current, directories, _ in os.walk(search_root):
            directories[:] = [name for name in directories if name not in skipped]
            folder = Path(current)
            if folder.name == PROJECT_DIR_NAME:
                if validate_project_root(folder)[0]:
                    candidates.add(folder.resolve())
                directories[:] = []

    ordered = sorted(candidates, key=lambda item: str(item).casefold())
    if not ordered:
        raise ReportError(
            f"Project folder not found. Use --root PATH or set {ENV_PROJECT_ROOT}; "
            "all expected workbooks and assets must be present."
        )
    if len(ordered) > 1:
        raise ReportError("Multiple valid project folders found; choose with --root PATH:\n" + "\n".join(map(str, ordered)))
    resolved_root = ordered[0]
    try:
        config_path.write_text(str(resolved_root), encoding="utf-8")
    except OSError:
        pass
    return resolved_root


def is_missing(value: Any) -> bool:
    if value is None:
        return True
    if isinstance(value, str):
        return value.strip().casefold() in {"", "#n/a", "#n/a n/a", "n/a", "na", "null", "none", "-"}
    return False


def as_number(value: Any) -> float | None:
    if is_missing(value) or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        number = float(value)
        return number if math.isfinite(number) else None
    text = str(value).strip().replace(" ", "")
    if "," in text and "." in text:
        text = text.replace(".", "").replace(",", ".") if text.rfind(",") > text.rfind(".") else text.replace(",", "")
    elif "," in text:
        text = text.replace(",", ".")
    try:
        number = float(text)
    except ValueError:
        return None
    return number if math.isfinite(number) else None


def as_date(value: Any, epoch: Any) -> date | None:
    if is_missing(value):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)):
        try:
            result = from_excel(value, epoch)
            return result.date() if isinstance(result, datetime) else result
        except (OverflowError, TypeError, ValueError):
            return None
    for pattern in ("%d/%m/%Y", "%Y-%m-%d", "%m/%d/%Y", "%Y%m%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(str(value).strip(), pattern).date()
        except ValueError:
            pass
    return None


def format_number(value: float | None, decimals: int = 2) -> str:
    if value is None:
        return "n.d."
    rendered = f"{value:,.{decimals}f}"
    return rendered.replace(",", "\0").replace(".", ",").replace("\0", ".")


def format_signed_number(value: float | None) -> str:
    if value is None:
        return "n.d."
    return f"+{format_number(value)}" if value > 0 else format_number(value)


def format_quote_delta(current: float, previous: float | None) -> str:
    if previous is None:
        return "n.d."
    difference = current - previous
    percentage = difference / previous * 100 if previous != 0 else None
    percentage_text = f"{format_signed_number(percentage)}%" if percentage is not None else "n.d."
    return f"{format_signed_number(difference)} ({percentage_text})"


def format_date(value: date | None) -> str:
    return value.strftime("%d/%m/%Y") if value else "n.d."


def format_date_long(value: date) -> str:
    return f"{WEEKDAYS_IT[value.weekday()]} {value.day} {MONTHS_IT[value.month - 1]} {value.year}"


def safe_text(value: Any) -> str:
    return html.escape(str(value), quote=True)


def calendar_text(value: Any) -> str:
    text = str(value or "").strip()
    return "" if text.casefold() in {"", "0x2a", "#n/a", "n/a", "na", "none", "null"} else text


def format_economic_time(value: Any, source_timezone: Any) -> tuple[str, int, int]:
    numeric = as_number(value)
    if numeric is not None:
        minutes = round((numeric % 1) * 24 * 60) % (24 * 60)
    else:
        text = calendar_text(value)
        match = re.fullmatch(r"(\d{1,2}):(\d{2})", text)
        if not match:
            return text or "n.d.", 0, 0
        minutes = int(match.group(1)) * 60 + int(match.group(2))

    zone = calendar_text(source_timezone).upper()
    offset_match = re.fullmatch(r"(?:GMT|UTC)\s*([+-])\s*(\d{1,2}):?(\d{2})", zone)
    if offset_match:
        sign = 1 if offset_match.group(1) == "+" else -1
        source_offset = sign * (int(offset_match.group(2)) * 60 + int(offset_match.group(3)))
    else:
        source_offsets = {
            "GMT": 0, "UTC": 0, "WET": 0, "WEST": 60,
            "CET": 60, "CEST": 120, "BST": 60, "EET": 120, "EEST": 180,
            "EST": -300, "EDT": -240, "CST": -360, "CDT": -300,
            "MST": -420, "MDT": -360, "PST": -480, "PDT": -420,
            "JST": 540, "KST": 540, "HKT": 480, "SGT": 480,
            "AEST": 600, "AEDT": 660,
        }
        source_offset = source_offsets.get(zone, 60)
    cet_minutes = minutes + 60 - source_offset
    day_shift, cet_minutes = divmod(cet_minutes, 24 * 60)
    return f"{cet_minutes // 60:02d}:{cet_minutes % 60:02d}", cet_minutes, day_shift


def country_flag(country_id: str, country_name: str) -> str:
    match = re.match(r"\s*([A-Z]{2})\s+Country\b", country_id, re.I)
    code = match.group(1).upper() if match else COUNTRY_CODES.get(country_name.casefold(), "")
    if code in {"EA", "EZ"}:
        code = "EU"
    if len(code) != 2 or not code.isalpha():
        return ""

    svg_open = '<svg class="economic-flag-svg" viewBox="0 0 30 20" aria-hidden="true">'
    svg_close = '<rect x=".5" y=".5" width="29" height="19" rx="1" fill="none" stroke="#d5ded8"/></svg>'
    vertical = {
        "IT": ("#009246", "#ffffff", "#ce2b37"),
        "FR": ("#0055a4", "#ffffff", "#ef4135"),
        "IE": ("#169b62", "#ffffff", "#ff883e"),
        "BE": ("#111111", "#f5d33f", "#ed2939"),
        "RO": ("#002b7f", "#fcd116", "#ce1126"),
        "MX": ("#006847", "#ffffff", "#ce1126"),
        "NG": ("#008751", "#ffffff", "#008751"),
    }
    if code in vertical:
        colors = vertical[code]
        artwork = "".join(
            f'<rect x="{index * 10}" y="0" width="10" height="20" fill="{color}"/>'
            for index, color in enumerate(colors)
        )
    elif code == "DE":
        artwork = '<rect width="30" height="6.67" fill="#111111"/><rect y="6.67" width="30" height="6.67" fill="#dd0000"/><rect y="13.34" width="30" height="6.66" fill="#ffce00"/>'
    elif code == "ES":
        artwork = '<rect width="30" height="5" fill="#aa151b"/><rect y="5" width="30" height="10" fill="#f1bf00"/><rect y="15" width="30" height="5" fill="#aa151b"/>'
    elif code == "PT":
        artwork = '<rect width="12" height="20" fill="#006600"/><rect x="12" width="18" height="20" fill="#ff0000"/>'
    elif code == "CZ":
        artwork = '<rect width="30" height="10" fill="#ffffff"/><rect y="10" width="30" height="10" fill="#d7141a"/><path d="M0 0L15 10L0 20Z" fill="#11457e"/>'
    elif code == "LV":
        artwork = '<rect width="30" height="20" fill="#9e3039"/><rect y="8" width="30" height="4" fill="#ffffff"/>'
    elif code in {"DK", "SE"}:
        background, cross = ("#c60c30", "#ffffff") if code == "DK" else ("#006aa7", "#fecc00")
        artwork = f'<rect width="30" height="20" fill="{background}"/><path d="M9 0V20M0 10H30" stroke="{cross}" stroke-width="3"/>'
    elif code in {"NL", "RU", "LU", "AT", "HU", "BG", "UA", "PL", "LT", "SI", "SK", "HR", "RS"}:
        palettes = {
            "NL": ("#ae1c28", "#ffffff", "#21468b"), "RU": ("#ffffff", "#0039a6", "#d52b1e"),
            "LU": ("#ed2939", "#ffffff", "#00a1de"), "AT": ("#ed2939", "#ffffff", "#ed2939"),
            "HU": ("#ce2939", "#ffffff", "#477050"), "BG": ("#ffffff", "#00966e", "#d62612"),
            "UA": ("#0057b7", "#ffd700", "#ffd700"), "PL": ("#ffffff", "#dc143c", "#dc143c"),
            "LT": ("#fdb913", "#006a44", "#c1272d"), "SI": ("#ffffff", "#005da4", "#ed1c24"),
            "SK": ("#ffffff", "#0b4ea2", "#ee1c25"), "HR": ("#ff0000", "#ffffff", "#171796"),
            "RS": ("#c6363c", "#0c4076", "#ffffff"),
        }
        colors = palettes[code]
        artwork = "".join(
            f'<rect x="0" y="{index * (20 / 3):.2f}" width="30" height="{20 / 3 + .03:.2f}" fill="{color}"/>'
            for index, color in enumerate(colors)
        )
    elif code == "US":
        stripe_height = 20 / 13
        artwork = "".join(
            f'<rect y="{index * stripe_height:.2f}" width="30" height="{stripe_height + .02:.2f}" fill="{"#b22234" if index % 2 == 0 else "#ffffff"}"/>'
            for index in range(13)
        )
        artwork += '<rect width="13" height="10.8" fill="#3c3b6e"/>'
        artwork += "".join(
            f'<circle cx="{2 + (row % 2) * 1.2 + col * 2.4:.1f}" cy="{1.5 + row * 2.2:.1f}" r=".42" fill="#ffffff"/>'
            for row in range(5) for col in range(5)
        )
    elif code == "GB":
        artwork = '<rect width="30" height="20" fill="#012169"/><path d="M0 0L30 20M30 0L0 20" stroke="#ffffff" stroke-width="5"/><path d="M0 0L30 20M30 0L0 20" stroke="#c8102e" stroke-width="2"/><path d="M15 0V20M0 10H30" stroke="#ffffff" stroke-width="7"/><path d="M15 0V20M0 10H30" stroke="#c8102e" stroke-width="3"/>'
    elif code == "CH":
        artwork = '<rect width="30" height="20" fill="#d52b1e"/><path d="M12 4H18V8H22V12H18V16H12V12H8V8H12Z" fill="#ffffff"/>'
    elif code == "JP":
        artwork = '<rect width="30" height="20" fill="#ffffff"/><circle cx="15" cy="10" r="5.8" fill="#bc002d"/>'
    elif code == "CN":
        artwork = '<rect width="30" height="20" fill="#de2910"/><path d="M6 2L7.2 5.5L11 5.5L8 7.7L9.2 11.2L6 9L2.8 11.2L4 7.7L1 5.5L4.8 5.5Z" fill="#ffde00"/>'
    elif code == "IN":
        artwork = '<rect width="30" height="6.67" fill="#ff9933"/><rect y="6.67" width="30" height="6.66" fill="#ffffff"/><rect y="13.33" width="30" height="6.67" fill="#138808"/><circle cx="15" cy="10" r="2.5" fill="none" stroke="#000080" stroke-width=".7"/>'
    elif code == "BR":
        artwork = '<rect width="30" height="20" fill="#009b3a"/><path d="M15 2L28 10L15 18L2 10Z" fill="#ffdf00"/><circle cx="15" cy="10" r="5" fill="#002776"/>'
    elif code == "TR":
        artwork = '<rect width="30" height="20" fill="#e30a17"/><circle cx="12" cy="10" r="5" fill="#ffffff"/><circle cx="14" cy="9" r="4" fill="#e30a17"/><path d="M20 6L21.2 8.6L24 8.9L21.9 10.8L22.5 13.6L20 12.2L17.5 13.6L18.1 10.8L16 8.9L18.8 8.6Z" fill="#ffffff"/>'
    elif code == "EU":
        artwork = '<rect width="30" height="20" fill="#003399"/>' + "".join(
            f'<circle cx="{15 + 5.2 * math.cos(index * math.tau / 12):.2f}" cy="{10 + 5.2 * math.sin(index * math.tau / 12):.2f}" r=".65" fill="#ffcc00"/>'
            for index in range(12)
        )
    elif code in {"AU", "NZ", "KR"}:
        artwork = '<rect width="30" height="20" fill="#012169"/>'
        if code in {"AU", "NZ"}:
            artwork += '<rect width="13" height="9" fill="#012169"/><path d="M0 0L13 9M13 0L0 9" stroke="#ffffff" stroke-width="2.4"/><path d="M0 0L13 9M13 0L0 9" stroke="#c8102e" stroke-width="1"/><path d="M6.5 0V9M0 4.5H13" stroke="#ffffff" stroke-width="3.2"/><path d="M6.5 0V9M0 4.5H13" stroke="#c8102e" stroke-width="1.5"/>'
            star_positions = ((21, 4), (25, 8), (18, 12), (25, 16)) if code == "AU" else ((22, 5), (26, 9), (21, 14), (26, 17))
            artwork += "".join(f'<circle cx="{x}" cy="{y}" r="1.1" fill="#ffffff"/>' for x, y in star_positions)
        else:
            artwork += '<circle cx="15" cy="10" r="3" fill="#cd2e3a"/><path d="M12 10A3 3 0 0 0 18 10A1.5 1.5 0 0 1 12 10Z" fill="#0047a0"/>'
    else:
        return ""
    return f'{svg_open}{artwork}{svg_close}'


def format_economic_value(value: Any) -> str:
    numeric = as_number(value)
    if numeric is None:
        return "n.d."
    raw = calendar_text(value)
    decimal_part = raw.partition(".")[2].rstrip("0") if "." in raw and "e" not in raw.casefold() else ""
    return format_number(numeric, min(3, len(decimal_part)))


def read_economic_calendar(workbook: Any) -> list[dict[str, Any]]:
    sheet = workbook["Ec_Calendar_Filtered"]
    rows = list(sheet.iter_rows(values_only=True))
    required_headers = {
        "country_name", "release_date", "release_time", "event_name", "period",
        "survey_median", "actual", "prior", "scaling_factor", "source_name",
    }
    header_index = next(
        (
            index
            for index, row in enumerate(rows)
            if required_headers.issubset({str(value or "").strip().casefold() for value in row})
        ),
        None,
    )
    if header_index is None:
        raise ReportError("Ec_Calendar_Filtered is missing required economic-calendar headers.")
    headers = [str(value or "").strip().casefold() for value in rows[header_index]]
    columns = {name: index for index, name in enumerate(headers) if name}

    def field(row: Sequence[Any], name: str) -> Any:
        index = columns.get(name)
        return row[index] if index is not None and index < len(row) else None

    events: list[dict[str, Any]] = []
    for row in rows[header_index + 1 :]:
        country_id = calendar_text(field(row, "id"))
        country_raw = calendar_text(field(row, "country_name"))
        event_raw = calendar_text(field(row, "event_name"))
        release_date = as_date(field(row, "release_date"), workbook.epoch)
        if not country_raw or not event_raw or release_date is None:
            continue

        country = COUNTRY_NAMES_IT.get(country_raw.casefold(), country_raw)
        event = (
            calendar_text(field(row, "traduzione sintetica"))
            or calendar_text(field(row, "traduzione"))
            or event_raw
        )
        if " — " in event:
            prefix, translated_event = event.split(" — ", 1)
            country_prefixes = {country_raw.casefold(), country.casefold()}
            if country_raw.casefold() == "united states":
                country_prefixes.update({"usa", "u.s.a.", "us", "u.s."})
            if prefix.strip().casefold() in country_prefixes:
                event = translated_event.strip()

        timezone = calendar_text(field(row, "timezone"))
        release_time, sort_time, day_shift = format_economic_time(field(row, "release_time"), timezone)
        release_date += timedelta(days=day_shift)
        period_raw = field(row, "period")
        period_date = as_date(period_raw, workbook.epoch)
        period = (
            format_date(period_date)
            if period_date is not None and isinstance(period_raw, (int, float, date, datetime))
            else calendar_text(period_raw) or "n.d."
        )
        scale = calendar_text(field(row, "scaling_factor"))
        currency = calendar_text(field(row, "currency"))
        if scale.casefold() in {"%", "percent", "percentage"}:
            unit = "%"
        else:
            unit = f"{currency} ({scale})" if currency and scale and currency.casefold() != scale.casefold() else currency or scale or "n.d."
        median_value = as_number(field(row, "survey_median"))
        actual_value = as_number(field(row, "actual"))
        actual_result = (
            "missing" if median_value is None or actual_value is None
            else "above" if actual_value > median_value
            else "below" if actual_value < median_value
            else "equal"
        )
        events.append(
            {
                "country": country,
                "flag": country_flag(country_id, country_raw),
                "release_date": release_date,
                "release_time": release_time,
                "sort_time": sort_time,
                "event": event,
                "period": period,
                "median": format_economic_value(field(row, "survey_median")),
                "actual": format_economic_value(field(row, "actual")),
                "actual_result": actual_result,
                "prior": format_economic_value(field(row, "prior")),
                "unit": unit,
                "source": calendar_text(field(row, "source_name")) or "n.d.",
            }
        )
    events.sort(key=lambda item: (item["release_date"], item["sort_time"], item["country"], item["event"]))
    return events


def render_economic_calendar(events: Sequence[dict[str, Any]]) -> str:
    if not events:
        return '<section class="section economic-calendar-section"><details class="economic-calendar"><summary><span class="economic-calendar-title">Calendario degli eventi economici della settimana</span><span class="economic-calendar-meta">Nessun evento nel periodo</span></summary></details></section>'

    def value_with_unit(event: dict[str, Any], field: str) -> str:
        value, unit = event[field], event["unit"]
        return value if value == "n.d." or unit == "n.d." else f"{value} {unit}"

    rows = "".join(
        "<tr>"
        f"<td data-label=\"Paese\"><span class=\"economic-country\"><span class=\"economic-flag\" aria-hidden=\"true\">{event['flag']}</span>{safe_text(event['country'])}</span></td>"
        f"<td data-label=\"Data\">{event['release_date']:%d/%m}</td>"
        f"<td data-label=\"Ora CET\">{safe_text(event['release_time'])}</td>"
        f"<td data-label=\"Evento\" class=\"economic-event\">{safe_text(event['event'])}</td>"
        f"<td data-label=\"Periodo\">{safe_text(event['period'])}</td>"
        f"<td data-label=\"Precedente\" class=\"number\">{safe_text(value_with_unit(event, 'prior'))}</td>"
        f"<td data-label=\"Previsto\" class=\"number\">{safe_text(value_with_unit(event, 'median'))}</td>"
        f"<td data-label=\"Dato effettivo\" class=\"number economic-actual actual-{event['actual_result']}\">{safe_text(value_with_unit(event, 'actual'))}</td>"
        f"<td data-label=\"Fonte\" class=\"economic-source\">{safe_text(event['source'])}</td></tr>"
        for event in events
    )
    summary = '<span class="economic-calendar-expand-label">clicca per espandere</span><span class="economic-calendar-collapse-label">clicca per comprimere</span>'
    return (
        '<section class="section economic-calendar-section"><details class="economic-calendar" open>'
        '<summary><span class="economic-calendar-title">Calendario degli eventi economici della settimana</span>'
        f'<span class="economic-calendar-meta">{summary}</span></summary>'
        '<div class="economic-calendar-scroll-hint">Scorri <span aria-hidden="true">&rarr;</span></div>'
        '<div class="economic-calendar-scroll"><table class="economic-calendar-table">'
        '<thead><tr><th>Paese</th><th>Data</th><th>Ora CET</th><th>Evento</th><th>Periodo</th>'
        '<th>Precedente</th><th>Previsto</th><th>Dato effettivo</th><th>Fonte</th></tr></thead>'
        f'<tbody>{rows}</tbody></table></div></details></section>'
    )


def read_history(workbook: Any, sheet_name: str) -> tuple[str, list[Observation]]:
    sheet = workbook[sheet_name]
    product = str(sheet["B1"].value or "").strip()
    headers = [str(sheet.cell(2, column).value or "").strip().casefold() for column in range(1, 6)]
    if headers != ["date", "open", "high", "low", "close"]:
        raise ReportError(f"'{sheet_name}' must have Date, OPEN, HIGH, LOW, CLOSE in A2:E2; found {headers}.")
    observations: list[Observation] = []
    for row in sheet.iter_rows(min_row=3, min_col=1, max_col=5, values_only=True):
        day, close = as_date(row[0], workbook.epoch), as_number(row[4])
        if day is not None and close is not None:
            observations.append(Observation(day, close))
    observations.sort(key=lambda item: item.day)
    return product, observations


def validate_delivery_title(product: str, sheet_name: str, report_day: date) -> None:
    months = {name: index for index, name in enumerate(("jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"), 1)}
    match = re.search(r"\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s*(\d{2,4})\b", product, re.I)
    if not match:
        return
    year = int(match.group(2))
    if year < 100:
        year += 2000
    month = months[match.group(1).casefold()[:3]]
    expected: tuple[int, int] | None = None
    if sheet_name == "Brent":
        index = report_day.year * 12 + report_day.month + 1
        expected = (index // 12, index % 12 + 1)
    elif sheet_name.endswith("_M1"):
        index = report_day.year * 12 + report_day.month
        expected = (index // 12, index % 12 + 1)
    elif sheet_name.endswith("_Y1"):
        expected = (report_day.year + 1, 1)
    if expected and (year, month) != expected:
        raise ReportError(
            f"{sheet_name}!B1 identifies {match.group(1)} {year}; "
            f"{report_day:%d/%m/%Y} requires {expected[1]:02d}/{expected[0]}."
        )


def calculate_bands(
    values: Sequence[float], window: int, deviations: float
) -> tuple[list[float | None], list[float | None], list[float | None]]:
    means: list[float | None] = []
    upper: list[float | None] = []
    lower: list[float | None] = []
    for index in range(len(values)):
        sample = values[max(0, index - window + 1) : index + 1]
        if len(sample) < window:
            means.append(None)
            upper.append(None)
            lower.append(None)
            continue
        mean = sum(sample) / window
        variance = sum((point - mean) ** 2 for point in sample) / window
        spread = math.sqrt(variance) * deviations
        means.append(mean)
        upper.append(mean + spread)
        lower.append(mean - spread)
    return means, upper, lower


def svg_line_path(
    values: Sequence[float | None],
    minimum: float,
    maximum: float,
    width: float,
    height: float,
    left: float,
    top: float,
    right: float,
    bottom: float,
) -> str:
    span = maximum - minimum or 1.0
    commands: list[str] = []
    for index, value in enumerate(values):
        if value is None:
            continue
        x = left + (width - left - right) * index / max(1, len(values) - 1)
        y = top + (height - top - bottom) * (maximum - value) / span
        is_new_segment = not commands or values[index - 1] is None
        commands.append(("M" if is_new_segment else "L") + f"{x:.2f},{y:.2f}")
    return " ".join(commands)


def render_sparkline(
    observations: Sequence[Observation], window: int, deviations: float, label: str, unit: str
) -> str:
    visible_observations = list(observations[-60:])
    values = [item.value for item in visible_observations]
    if not visible_observations:
        return '<div class="chart-empty">Serie non disponibile</div>'
    means, upper, lower = calculate_bands(values, window, deviations)
    first_valid = next(
        (index for index, (mean, high, low) in enumerate(zip(means, upper, lower))
         if mean is not None and high is not None and low is not None),
        None,
    )
    if first_valid is None:
        return '<div class="chart-empty">Storico insufficiente per le bande di Bollinger</div>'
    visible_observations = visible_observations[first_valid:]
    values = values[first_valid:]
    means = means[first_valid:]
    upper = upper[first_valid:]
    lower = lower[first_valid:]
    plotted = values + upper + lower
    minimum, maximum = min(plotted), max(plotted)
    if minimum == maximum:
        minimum -= 1
        maximum += 1
    else:
        padding = (maximum - minimum) * 0.06
        minimum -= padding
        maximum += padding
    width, height, left, top, right, bottom = 360.0, 144.0, 47.0, 12.0, 7.0, 35.0
    plot_height = height - top - bottom
    span = maximum - minimum
    band_points: list[str] = []
    for index, value in enumerate(upper):
        x = left + (width - left - right) * index / max(1, len(values) - 1)
        y = top + plot_height * (maximum - value) / span
        band_points.append(f"{x:.2f},{y:.2f}")
    for index in reversed(range(len(lower))):
        value = lower[index]
        x = left + (width - left - right) * index / max(1, len(values) - 1)
        y = top + plot_height * (maximum - value) / span
        band_points.append(f"{x:.2f},{y:.2f}")
    band = f'<polygon class="spark-band" points="{" ".join(band_points)}"/>' if band_points else ""
    price_path = svg_line_path(values, minimum, maximum, width, height, left, top, right, bottom)
    average_path = svg_line_path(means, minimum, maximum, width, height, left, top, right, bottom)
    date_start = format_date(visible_observations[0].day)[0:5]
    date_end = format_date(visible_observations[-1].day)[0:5]
    y_ticks: list[str] = []
    for step in range(3):
        y = top + plot_height * step / 2
        value = maximum - span * step / 2
        y_ticks.append(
            f'<line class="spark-grid" x1="{left}" y1="{y:.2f}" x2="{width-right}" y2="{y:.2f}"/>'
            f'<text class="spark-axis" x="{left-4}" y="{y+3:.2f}" text-anchor="end">{format_number(value, 0)}</text>'
        )
    last_y = top + plot_height * (maximum - values[-1]) / span
    last_x = width - right
    x_ticks: list[str] = []
    tick_indices = sorted({round((len(values) - 1) * fraction) for fraction in (0, 1 / 3, 2 / 3, 1)})
    for index in tick_indices:
        x = left + (width - left - right) * index / max(1, len(values) - 1)
        anchor = "start" if index == 0 else "end" if index == len(values) - 1 else "middle"
        tick_date = format_date(visible_observations[index].day)[0:5]
        x_ticks.append(
            f'<text class="spark-axis" x="{x:.2f}" y="{height-18}" text-anchor="{anchor}">{tick_date}</text>'
        )
    return (
        f'<svg class="sparkline" viewBox="0 0 {width:g} {height:g}" role="img" '
        f'aria-label="Prezzo {safe_text(label)} in {safe_text(unit)}, dal {date_start} al {date_end}">'
        f'{"".join(y_ticks)}{band}'
        f'<path class="spark-average" d="{average_path}"/>'
        f'<path class="spark-price" d="{price_path}"/>'
        f'<circle class="spark-last" cx="{last_x:.2f}" cy="{last_y:.2f}" r="3.2"/>'
        f'{"".join(x_ticks)}'
        f'<text class="spark-axis-title" x="9" y="{top+plot_height/2:.2f}" text-anchor="middle" '
        f'transform="rotate(-90 9 {top+plot_height/2:.2f})">Prezzo ({safe_text(unit)})</text>'
        f'<text class="spark-axis-title" x="{left+(width-left-right)/2:.2f}" y="{height-2}" text-anchor="middle">Data</text>'
        '</svg>'
    )


def make_kpi(
    label: str,
    product: str,
    unit: str,
    observations: list[Observation],
    window: int,
    deviations: float,
) -> dict[str, Any]:
    latest = observations[-1] if observations else None
    previous = observations[-2] if len(observations) > 1 else None
    change = latest.value - previous.value if latest and previous else None
    percentage = (
        change / previous.value * 100
        if change is not None and previous is not None and previous.value != 0
        else None
    )
    trend = "up" if change is not None and change > 0 else "down" if change is not None and change < 0 else "flat"
    return {
        "label": label,
        "product": product,
        "unit": unit,
        "latest": latest.value if latest else None,
        "latest_day": latest.day if latest else None,
        "change": change,
        "change_pct": percentage,
        "trend": trend,
        "sparkline": render_sparkline(observations, window, deviations, label, unit),
    }


def render_kpi_card(kpi: dict[str, Any]) -> str:
    percentage = f"{format_number(kpi['change_pct'])}%" if kpi["change_pct"] is not None else "n.d."
    delivery = compact_kpi_delivery(kpi["product"])
    price_decimals = 3 if kpi["unit"] == "USD/EUR" else 2
    return (
        '<article class="kpi-card">'
        f'<div class="kpi-top"><h3>{safe_text(kpi["label"])}</h3>'
        f'<div class="kpi-top-meta"><span class="kpi-delivery">{safe_text(delivery)}</span>'
        f'<span class="kpi-observation-date">Ultima osservazione: {format_date(kpi["latest_day"])}</span></div></div>'
        f'<div class="kpi-price"><strong>{format_number(kpi["latest"], price_decimals)}</strong>'
        f'<span>{safe_text(kpi["unit"])}</span></div>'
        f'<div class="kpi-change {kpi["trend"]}"><span>Δ {format_number(kpi["change"], price_decimals)} ({percentage})</span></div>'
        f'{kpi["sparkline"]}'
        '<div class="spark-legend"><span><i class="legend-price"></i>Prezzo</span>'
        '<span><i class="legend-average"></i>Media mobile</span>'
        '<span><i class="legend-band"></i>Bande</span></div></article>'
    )


def render_kpi_groups(kpis: Sequence[dict[str, Any]]) -> str:
    families = (
        ("Petrolio, GNL, Emissioni e Cambio", lambda item: item["label"].startswith(("Brent", "JKM", "EUA", "EUR/USD"))),
        ("GAS EUROPEO", lambda item: item["label"].startswith(("TTF", "PSV"))),
        ("Power", lambda item: item["label"].startswith(("PUN", "Italy"))),
    )
    sections: list[str] = []
    for heading, predicate in families:
        cards = "".join(render_kpi_card(item) for item in kpis if predicate(item))
        if cards:
            sections.append(
                f'<section class="kpi-family"><div class="kpi-family-heading"><h3>{heading}</h3>'
                '<span class="kpi-scroll-hint">Scorri <span aria-hidden="true">&rarr;</span></span></div>'
                f'<div class="kpi-grid">{cards}</div></section>'
            )
    return "".join(sections)


MONTH_NUMBER = {
    name: index
    for index, name in enumerate(
        ("jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"),
        1,
    )
}


def normalize_year(value: str) -> int:
    year = int(value)
    return year + 2000 if year < 100 else year


def delivery_details(description: str) -> tuple[str, date] | None:
    text = " ".join(description.split())
    quarter_range = re.search(
        r"\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)"
        r"\s*-\s*(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s+(\d{2,4})\b",
        text,
        re.I,
    )
    if quarter_range:
        start_month = MONTH_NUMBER[quarter_range.group(1).casefold()[:3]]
        end_month = MONTH_NUMBER[quarter_range.group(2).casefold()[:3]]
        year = normalize_year(quarter_range.group(3))
        if end_month - start_month in (2, -10):
            quarter = (start_month - 1) // 3 + 1
            return f"Q{quarter} {year}", date(year, start_month, 1)

    winter = re.search(r"\bWin(?:ter)?\s+(\d{2,4})\s*/\s*(\d{2,4})\b", text, re.I)
    if winter:
        year = normalize_year(winter.group(1))
        next_year = normalize_year(winter.group(2))
        return f"Win-{str(year)[-2:]}/{str(next_year)[-2:]}", date(year, 10, 1)

    summer = re.search(r"\b(?:Se\s+)?Sum(?:mer)?\s+(\d{2,4})\b", text, re.I)
    if summer:
        year = normalize_year(summer.group(1))
        return f"Sum-{str(year)[-2:]}", date(year, 4, 1)

    annual = re.search(r"\b(?:Year|YR|YR\s+FT|Calendar|Cal)\s+(\d{4})\b", text, re.I)
    if annual:
        year = int(annual.group(1))
        return f"Cal {year}", date(year, 1, 1)

    month = re.search(
        r"\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s*(\d{2,4})\b",
        text,
        re.I,
    )
    if not month:
        return None
    month_number = MONTH_NUMBER[month.group(1).casefold()[:3]]
    year = normalize_year(month.group(2))
    start = date(year, month_number, 1)
    upper = text.upper()
    if re.search(r"\b(?:Q|QRT|QTR|QUARTER)\b", upper):
        quarter = (month_number - 1) // 3 + 1
        return f"Q{quarter} {year}", date(year, (quarter - 1) * 3 + 1, 1)
    if re.search(r"\b(?:Y|YR|YEAR|CAL|CALENDAR)\b", upper):
        return f"Cal {year}", date(year, 1, 1)
    if re.search(r"\bS\b", upper):
        if month_number == 10:
            return f"Win-{str(year)[-2:]}/{str(year + 1)[-2:]}", date(year, 10, 1)
        return f"Sum-{str(year)[-2:]}", date(year, 4, 1)
    return f"{start:%b %Y}", start


def compact_kpi_delivery(product: str) -> str:
    if product.strip().upper() in {"EURUSD", "EUR/USD"} or re.search(r"\bspot\b", product, re.I):
        return "Spot"
    quarter = re.search(r"\bQ([1-4])\s+(\d{2,4})\b", product, re.I)
    if quarter:
        year = normalize_year(quarter.group(2))
        return f"Q{quarter.group(1)} {str(year)[-2:]}"
    parsed = delivery_details(product.replace("-", " "))
    if parsed is None:
        return "n.d."
    delivery = parsed[0]
    month = re.fullmatch(r"([A-Za-z]{3}) (\d{4})", delivery)
    if month:
        return f"{month.group(1)}{month.group(2)[-2:]}"
    year = re.fullmatch(r"Cal (\d{4})", delivery)
    if year:
        return f"Cal{year.group(1)[-2:]}"
    return delivery


def delivery_category(description: str) -> int:
    text = " ".join(description.split()).upper()
    if re.search(r"\b(?:Q|QRT|QTR|QUARTER)\b|\b(?:JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)\s*-\s*(?:JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)\b", text):
        return 1
    if re.search(r"\b(?:WIN|WINTER|SUM|SUMMER)\b|\bS\b", text):
        return 2
    if re.search(r"\b(?:Y|YR|YEAR|CAL|CALENDAR)\b", text):
        return 3
    return 0


def classify_market(description: str, ticker: str, commodity: str) -> str:
    text = f"{description} {ticker}".upper()
    if commodity == "gas":
        for market, pattern in (("TTF", r"\bTTF\b"), ("PSV", r"\bPSV\b"), ("PEG", r"\bPEG\b"), ("PVB", r"\bPVB\b")):
            if re.search(pattern, text):
                return market
        return "ND"
    for market, pattern in (
        ("IT", r"ITALIAN|ITALY|\bIT\b"),
        ("FR", r"FRENCH|FRANCE|\bFR\b"),
        ("ES", r"SPANISH|SPAIN|\bES\b|OMIP"),
        ("DE", r"PHELIX|GERMAN|GERMANY|\bDE\b"),
    ):
        if re.search(pattern, text):
            return market
    return "ND"


def read_forward_quotes(workbook: Any, sheet_name: str, commodity: str) -> list[ForwardQuote]:
    sheet = workbook[sheet_name]
    headers = [str(sheet.cell(1, column).value or "").strip().casefold() for column in range(1, sheet.max_column + 1)]
    previous_headers = ["ticker", "description", "last_dt", "last_value", "previous_dt", "previous_value"]
    legacy_headers = ["ticker", "description", "dt", "value"]
    if headers not in (previous_headers, legacy_headers):
        raise ReportError(
            f"'{sheet_name}' must have Ticker, Description, Last_DT, Last_Value, Previous_DT, Previous_Value "
            f"or legacy Ticker, Description, DT, Value headers; found {headers}."
        )
    has_previous = headers == previous_headers
    quotes: list[ForwardQuote] = []
    for row in sheet.iter_rows(min_row=2, min_col=1, max_col=len(headers), values_only=True):
        if has_previous:
            ticker, description, raw_day, raw_value, raw_previous_day, raw_previous_value = row
        else:
            ticker, description, raw_day, raw_value = row
            raw_previous_day = raw_previous_value = None
        if is_missing(description) and is_missing(raw_value):
            continue
        numeric_value = as_number(raw_value)
        previous_value = as_number(raw_previous_value)
        delivery = delivery_details(str(description or ""))
        if numeric_value is None or delivery is None:
            LOGGER.warning("Skipping unmappable quote in %s: %s", sheet_name, description)
            continue
        quotes.append(
            ForwardQuote(
                commodity=commodity,
                market=classify_market(str(description or ""), str(ticker or ""), commodity),
                ticker=str(ticker or ""),
                description=str(description or ""),
                delivery=delivery[0],
                delivery_order=delivery[1],
                day=as_date(raw_day, workbook.epoch),
                value=numeric_value,
                unit=UNITS[commodity],
                previous_day=as_date(raw_previous_day, workbook.epoch),
                previous_value=previous_value,
            )
        )
    if quotes and all(quote.value == 0 for quote in quotes) and any(
        quote.previous_value not in (None, 0) for quote in quotes
    ):
        LOGGER.warning("All latest values in %s are zero; falling back to previous available quotes.", sheet_name)
        quotes = [
            replace(quote, day=quote.previous_day, value=quote.previous_value, previous_day=None, previous_value=None)
            if quote.previous_value is not None
            else quote
            for quote in quotes
        ]
    return sorted(
        quotes,
        key=lambda item: (
            item.market,
            delivery_category(item.description),
            item.delivery_order,
            item.description.casefold(),
        ),
    )


def svg_curve(
    quotes: Sequence[ForwardQuote], label: str, report_day: date, angled_labels: bool = False
) -> str:
    if not quotes:
        return '<div class="chart-empty">Curva non disponibile per questo mercato</div>'
    width, height = 760.0, 42.0 + 54.4 * len(quotes)
    left, right, top, bottom = 52.0, 48.0 if angled_labels else 12.0, 16.0, 68.0
    values = [quote.value for quote in quotes]
    previous_values = [quote.previous_value for quote in quotes]
    plotted_values = values + [value for value in previous_values if value is not None]
    minimum, maximum = min(plotted_values), max(plotted_values)
    if minimum == maximum:
        minimum -= 1
        maximum += 1
    span = maximum - minimum
    coordinates: list[tuple[float, float]] = []
    for index, quote in enumerate(quotes):
        x = left + (width - left - right) * index / max(1, len(quotes) - 1)
        y = top + (height - top - bottom) * (maximum - quote.value) / span
        coordinates.append((x, y))
    path = " ".join(
        ("M" if index == 0 else "L") + f"{x:.2f},{y:.2f}"
        for index, (x, y) in enumerate(coordinates)
    )
    grid: list[str] = []
    for step in range(5):
        y = top + (height - top - bottom) * step / 4
        value = maximum - span * step / 4
        grid.append(
            f'<line class="grid-line" x1="{left}" y1="{y:.2f}" x2="{width-right}" y2="{y:.2f}"/>'
            f'<text class="axis-label" x="{left-8}" y="{y+4:.2f}" text-anchor="end">{format_number(value, 0)}</text>'
        )
    points = "".join(
        f'<circle class="curve-point{" stale" if quote.day != report_day else ""}" '
        f'cx="{x:.2f}" cy="{y:.2f}" r="4">'
        f'<title>{safe_text(quote.delivery)}: {format_number(quote.value)} {safe_text(quote.unit)} '
        f'({format_date(quote.day)})</title></circle>'
        for quote, (x, y) in zip(quotes, coordinates)
    )
    labels: list[str] = []
    for index, (quote, (x, _)) in enumerate(zip(quotes, coordinates)):
        anchor = "middle" if angled_labels else "start" if index == 0 else "end" if index == len(quotes) - 1 else "middle"
        label_y = height - 35 if angled_labels else height - 17
        row_class = " row-alt" if index % 2 else ""
        labels.append(
            f'<text class="axis-label delivery-label{row_class}{" angled" if angled_labels else ""}" '
            f'x="{x:.2f}" y="{label_y:.2f}" text-anchor="{anchor}">'
            f'{safe_text(quote.delivery)}</text>'
        )
    return (
        f'<svg class="curve-svg" viewBox="0 0 {width:g} {height:g}" role="img" '
        f'aria-label="Curva forward {safe_text(label)}">'
        f'{"".join(grid)}<path class="curve-line" d="{path}"/>'
        f'{f"<path class=\"curve-line curve-previous\" d=\"{svg_line_path(previous_values, minimum, maximum, width, height, left, top, right, bottom)}\"/>" if any(value is not None for value in previous_values) else ""}'
        f'{points}{"".join(labels)}</svg>'
    )


def ordered_forward_markets(quotes: Sequence[ForwardQuote], commodity: str) -> tuple[str, ...]:
    available = {quote.market for quote in quotes if quote.market != "ND"}
    preferred = ("TTF", "PSV", "PEG", "PVB") if commodity == "gas" else ("IT", "DE", "FR", "ES")
    return tuple(market for market in preferred if market in available) + tuple(sorted(available - set(preferred)))


def render_forward_market_filter(
    power_quotes: Sequence[ForwardQuote], gas_quotes: Sequence[ForwardQuote]
) -> tuple[str, str, str]:
    gas_markets = ordered_forward_markets(gas_quotes, "gas")
    power_markets = ordered_forward_markets(power_quotes, "power")
    if "TTF" in gas_markets:
        default_commodity, default_market = "gas", "TTF"
    elif gas_markets:
        default_commodity, default_market = "gas", gas_markets[0]
    elif power_markets:
        default_commodity, default_market = "power", power_markets[0]
    else:
        default_commodity, default_market = "gas", ""

    rows: list[str] = []
    for commodity, row_label, markets in (
        ("gas", "Gas", gas_markets),
        ("power", "Power", power_markets),
    ):
        options = "".join(
            f'<label class="market-radio"><input type="radio" name="forward-market" '
            f'value="{safe_text(market)}" data-commodity="{commodity}" '
            f'{"checked" if commodity == default_commodity and market == default_market else ""}>'
            f'<span>{safe_text(market)}</span></label>'
            for market in markets
        )
        rows.append(
            f'<div class="market-filter-row"><span class="market-filter-label">{row_label}</span>'
            f'<div class="market-filter-options">{options}</div></div>'
        )
    return '<fieldset class="forward-market-filter"><legend>Mercato</legend>' + "".join(rows) + '</fieldset>', default_commodity, default_market


def render_forward_panel(
    commodity: str, quotes: Sequence[ForwardQuote], report_day: date, active_commodity: str
) -> str:
    available_markets = ordered_forward_markets(quotes, commodity)
    preferred_market = "IT" if commodity == "power" else "TTF"
    initial_market = preferred_market if preferred_market in available_markets else next(iter(available_markets), None)
    curve_views: list[str] = []
    for market in available_markets:
        market_quotes = [quote for quote in quotes if quote.market == market]
        curve_title = f"{market} Power Baseload" if commodity == "power" else market
        curve_views.append(
            f'<div class="curve-view" data-curve="{safe_text(market)}" {"hidden" if market != initial_market else ""}>'
            f'<h3 class="curve-title">{safe_text(curve_title)}</h3>'
            f'{svg_curve(market_quotes, curve_title, report_day, angled_labels=commodity == "gas" and market == "TTF")}</div>'
        )
    has_previous = any(quote.previous_value is not None for quote in quotes)
    rows = "".join(
        f'<tr data-market="{safe_text(quote.market)}" {"hidden" if quote.market != initial_market else ""}><td>{safe_text(quote.market + " Power Baseload" if commodity == "power" else quote.market)}</td>'
        f'<td>{safe_text(compact_kpi_delivery(quote.delivery))}</td>'
        f'<td class="number">{format_number(quote.value)}{"*" if quote.day is not None and quote.day < report_day else ""}</td>'
        f'<td class="quote-date">{format_date(quote.day)}</td>'
        f'<td class="number {"delta-up" if quote.previous_value is not None and quote.value > quote.previous_value else "delta-down" if quote.previous_value is not None and quote.value < quote.previous_value else "delta-flat"}" title="D-1: {format_date(quote.previous_day)}">'
        f'{format_quote_delta(quote.value, quote.previous_value)}</td></tr>'
        for quote in quotes
    )
    commodity_label = "Power" if commodity == "power" else "Gas"
    panel_id = "power" if commodity == "power" else "gas"
    curve_legend = (
        '<div class="curve-legend"><span><i class="curve-key-current"></i>Ultima quotazione</span>'
        f'{"<span><i class=\"curve-key-previous\"></i>D-1</span>" if has_previous else ""}'
        '<span><i class="curve-key-stale"></i>Quotazione non aggiornata a oggi</span></div>'
    )
    return (
        f'<section class="forward-panel" id="{panel_id}-panel" data-panel="{panel_id}" '
        f'{"hidden" if commodity != active_commodity else ""}>'
        '<div class="forward-layout"><div class="forward-table-side"><div class="table-scroll"><table class="data-table">'
        f'<caption>{commodity_label} ({safe_text(UNITS[commodity])}): ultime quotazioni forward disponibili<br>Δ rispetto al D-1<br>'
        '* Quotazione precedente alla data del report.</caption>'
        '<thead><tr><th>Mercato</th><th>Prodotto</th><th>Ultimo prezzo</th>'
        '<th>Data quotazione</th><th>Δ vs D-1</th></tr></thead>'
        f'<tbody>{rows}</tbody></table></div></div>'
        f'<div class="forward-chart-side"><div class="curve-chart">{"".join(curve_views)}</div>{curve_legend}</div></div></section>'
    )


def load_map_boundaries(root: Path) -> dict[str, Any]:
    path = root / MAP_BOUNDARIES_FILE
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, UnicodeError, json.JSONDecodeError) as error:
        raise ReportError(f"Could not load the Europe country-boundary asset: {error}") from error
    features = data.get("features")
    found = {feature.get("code") for feature in features or [] if feature.get("highlight")}
    required = {"IT", "FR", "ES", "DE", "CH", "AT"}
    if not isinstance(features, list) or not required.issubset(found):
        raise ReportError("The Europe map asset must contain geographic polygons for IT, FR, ES, DE, CH, and AT.")
    return data


def render_spot_map(
    spot_values: dict[str, tuple[float, date | None]], map_boundaries: dict[str, Any]
) -> str:
    available = [spot_values[source][0] for _, _, source in SPOT_COUNTRIES if source in spot_values]
    minimum, maximum = (min(available), max(available)) if available else (0.0, 1.0)
    no_relative_range = len(available) <= 1 or minimum == maximum
    min_lon, min_lat, max_lon, max_lat = map_boundaries["bbox"]
    width, height, padding = 960.0, 620.0, 20.0
    target_codes = {code for code, _, _ in SPOT_COUNTRIES}

    def project(longitude: float, latitude: float) -> tuple[float, float]:
        x = padding + (longitude - min_lon) / (max_lon - min_lon) * (width - 2 * padding)
        y = padding + (max_lat - latitude) / (max_lat - min_lat) * (height - 2 * padding)
        return x, y

    def path_for_geometry(geometry: dict[str, Any]) -> str:
        kind = geometry.get("type")
        coordinates = geometry.get("coordinates", [])
        polygons = [coordinates] if kind == "Polygon" else coordinates if kind == "MultiPolygon" else []
        commands: list[str] = []
        for polygon in polygons:
            for ring in polygon:
                if len(ring) < 3:
                    continue
                projected = [project(float(point[0]), float(point[1])) for point in ring]
                commands.append("M" + " L".join(f"{x:.2f},{y:.2f}" for x, y in projected) + " Z")
        return " ".join(commands)

    def price_color(value: float | None) -> str:
        if value is None:
            return "#e2e8e3"
        if no_relative_range:
            return "#64b88a"
        ratio = max(0.0, min(1.0, (value - minimum) / (maximum - minimum)))
        stops = ((0.0, (225, 241, 231)), (0.5, (100, 184, 138)), (1.0, (0, 107, 72)))
        for index in range(len(stops) - 1):
            left, right = stops[index], stops[index + 1]
            if ratio <= right[0]:
                amount = (ratio - left[0]) / (right[0] - left[0])
                rgb = tuple(round(a + (b - a) * amount) for a, b in zip(left[1], right[1]))
                return "#" + "".join(f"{channel:02x}" for channel in rgb)
        return "#006b48"

    feature_markup: list[str] = []
    labels: list[str] = []
    for feature in map_boundaries["features"]:
        code = str(feature.get("code") or "")
        is_target = code in target_codes
        item = next((spot_values[source] for target, _, source in SPOT_COUNTRIES if target == code and source in spot_values), None)
        value, observation_day = item if item else (None, None)
        fill = price_color(value) if is_target else "#e4e9e5"
        css_class = "map-country target" if is_target else "map-country context"
        feature_markup.append(
            f'<path class="{css_class}" fill="{fill}" d="{path_for_geometry(feature["geometry"])}">'
            f'<title>{safe_text(code if is_target else feature.get("name", code))}</title></path>'
        )
        if not is_target:
            continue
        label_lon, label_lat = feature.get("label", [0, 0])
        x, y = project(float(label_lon), float(label_lat))
        price_text = format_number(value)
        labels.append(
            f'<g class="map-label" transform="translate({x:.2f} {y:.2f})">'
            f'<text class="map-label-price" x="0" y="7" text-anchor="middle">{safe_text(price_text)}</text>'
            f'<title>{safe_text(price_text)}</title></g>'
        )

    middle = format_number((minimum + maximum) / 2) if available else "n.d."
    scale_class = " no-data" if not available else " neutral" if no_relative_range else ""
    if not available:
        scale_note = "Prezzi Day-Ahead non disponibili"
    elif len(available) == 1:
        scale_note = "Scala neutra: un solo prezzo valido"
    elif minimum == maximum:
        scale_note = "Scala neutra: prezzi uguali"
    else:
        scale_note = "Colori relativi ai prezzi validi mostrati"
    svg = (
        f'<svg class="geo-map" viewBox="0 0 {width:g} {height:g}" role="img" '
        'aria-label="Mappa geografica dei prezzi Power Day-Ahead in Europa">'
        '<rect class="map-water" x="0" y="0" width="960" height="620" rx="8"/>'
        f'{"".join(feature_markup)}{"".join(labels)}</svg>'
    )
    observation_dates = " · ".join(
        f"{safe_text(code)} {format_date(spot_values[source][1])}"
        for code, _, source in SPOT_COUNTRIES
        if source in spot_values
    )
    return (
        f'<div class="geo-map-wrap">{svg}</div>'
        '<div class="map-legend"><span>Prezzo (€/MWh)</span>'
        f'<span class="map-scale{scale_class}"><i></i><b>{format_number(minimum) if available else "n.d."}</b>'
        f'<b>{middle}</b><b>{format_number(maximum) if available else "n.d."}</b></span>'
        f'<span class="map-scale-note">{safe_text(scale_note)}</span>'
        f'<span class="map-observation-dates">Osservazioni: {observation_dates or "n.d."}</span></div>'
    )


def read_gas_storage(workbook: Any) -> list[dict[str, Any]]:
    sheet = workbook["GIE_storage"]
    headers = {str(sheet.cell(4, column).value or "").strip().casefold(): column - 1 for column in range(1, sheet.max_column + 1)}
    required = ("ticker", "area", "riempimento (%)", "data dato", "media 5a (%)", "riempimento (twh)", "capacità totale (twh)")
    if any(header not in headers for header in required):
        raise ReportError("GIE_storage is missing required storage headers in row 4.")
    records: list[dict[str, Any]] = []
    for row in sheet.iter_rows(min_row=5, min_col=1, max_col=sheet.max_column, values_only=True):
        area = str(row[headers["area"]] or "").strip()
        if not area:
            continue
        ticker = str(row[headers["ticker"]] or "").strip()
        match = re.match(r"CGIE([A-Z]{2})FU\b", ticker, re.I)
        if not match:
            continue
        records.append({
            "area": area,
            "code": match.group(1).upper(),
            "level": as_number(row[headers["riempimento (%)"]]),
            "day": as_date(row[headers["data dato"]], workbook.epoch),
            "average": as_number(row[headers["media 5a (%)"]]),
            "inventory": as_number(row[headers["riempimento (twh)"]]),
            "capacity": as_number(row[headers["capacità totale (twh)"]]),
        })
    return records


def render_gas_storage(records: Sequence[dict[str, Any]]) -> str:
    records_by_code = {record["code"]: record for record in records}
    selected_records = [records_by_code[code] for code in ("EU", "DE", "IT", "NL", "FR", "AT") if code in records_by_code]
    if not selected_records:
        return '<p class="empty-note">Dati di stoccaggio non disponibili.</p>'
    cards: list[str] = []
    for record in selected_records:
        level, average = record["level"], record["average"]
        level_text = f"{format_number(level)}%" if level is not None else "n.d."
        average_text = f"{format_number(average)}%" if average is not None else "n.d."
        flag = country_flag(f'{record["code"]} Country', "") if record["code"] else ""
        if not flag and record["code"]:
            flag = f'<span class="storage-flag-code">{safe_text(record["code"])}</span>'
        ring = ""
        if level is not None:
            ring = f'<circle class="storage-level" cx="100" cy="100" r="78" pathLength="100" stroke-dasharray="{max(0, min(100, level)):.2f} 100" transform="rotate(-90 100 100)"/>'
        marker = ""
        if average is not None:
            angle = math.tau * max(0, min(100, average)) / 100 - math.pi / 2
            inner_x, inner_y = 100 + 69 * math.cos(angle), 100 + 69 * math.sin(angle)
            outer_x, outer_y = 100 + 87 * math.cos(angle), 100 + 87 * math.sin(angle)
            marker = f'<line class="storage-marker" x1="{inner_x:.2f}" y1="{inner_y:.2f}" x2="{outer_x:.2f}" y2="{outer_y:.2f}"/>'
        inventory = format_number(record["inventory"], 0)
        capacity = format_number(record["capacity"], 0)
        cards.append(
            f'<article class="storage-item"><h3>{safe_text(record["area"])} <span class="storage-flag" aria-hidden="true">{flag}</span></h3>'
            f'<div class="storage-donut"><svg viewBox="0 0 200 200" aria-hidden="true"><circle class="storage-track" cx="100" cy="100" r="78"/>{ring}{marker}</svg>'
            f'<div class="storage-center"><strong>{level_text}</strong><span>Media 5 anni {average_text}</span></div></div>'
            f'<div class="storage-amounts"><div><strong>{inventory} TWh</strong><span>In stoccaggio</span></div><div><strong>{capacity} TWh</strong><span>Capacità totale</span></div></div>'
            f'<div class="storage-date">Dato: {format_date(record["day"])}</div></article>'
        )
    return (
            '<p class="storage-scroll-hint">Scorri <span aria-hidden="true">&rarr;</span></p>'
        '<div class="storage-grid" tabindex="0" role="region" aria-label="Stoccaggi per area">' + "".join(cards) + '</div>'
        '<p class="storage-legend"><span><i class="storage-key-level"></i>Riempimento attuale</span>'
        '<span><i class="storage-key-average"></i>Media degli ultimi 5 anni</span><span>Fonte: GIE</span></p>'
    )


def weather_data(
    workbook: Any, report_day: date
) -> tuple[
    list[date],
    list[float | None],
    list[float | None],
    list[float | None],
    list[float | None],
    list[float | None],
    list[float | None],
]:
    sheet = workbook["Weather"]
    rows = list(sheet.iter_rows(values_only=True))
    block_names = (
        "actual",
        "forecast - latest",
        "forecast - previous",
        "forecast - ensamble min",
        "forecast - ensamble max",
        "10_year_normal",
    )
    section_rows = {
        str(row[1] or "").strip().casefold(): index
        for index, row in enumerate(rows)
        if len(row) > 1 and str(row[1] or "").strip().casefold() in block_names
    }

    def read_temperature_block(section: str) -> dict[date, float | None]:
        section_name = section.casefold()
        if section_name not in section_rows:
            raise ReportError(f"Weather workbook is missing the '{section}' section.")
        start = section_rows[section_name]
        end = min((index for index in section_rows.values() if index > start), default=len(rows))
        header_index = next(
            (
                index
                for index in range(start + 1, end)
                if any(str(value or "").strip().casefold() == "reported time" for value in rows[index])
            ),
            None,
        )
        if header_index is None:
            raise ReportError(f"Weather section '{section}' has no Reported Time header.")
        headers = [str(value or "").strip().casefold() for value in rows[header_index]]
        date_column = next((index for index, value in enumerate(headers) if value == "reported time"), None)
        temperature_column = next(
            (index for index, value in enumerate(headers) if "temperature" in value and "°c" in value),
            None,
        )
        if date_column is None or temperature_column is None:
            raise ReportError(f"Weather section '{section}' must contain Reported Time and Temperature (°C).")

        region = next(
            (str(row[2] or "").strip() for row in rows[start:header_index] if len(row) > 2 and str(row[1] or "").strip().casefold() == "region name"),
            "",
        )
        location = next(
            (str(row[2] or "").strip() for row in rows[start:header_index] if len(row) > 2 and str(row[1] or "").strip().casefold() == "location"),
            "",
        )
        if region.casefold() != "italy" or location.casefold() != "it":
            raise ReportError(f"Weather section '{section}' must identify Italy / IT; found {region} / {location}.")

        series: dict[date, float | None] = {}
        for row in rows[header_index + 1 : end]:
            day = as_date(row[date_column] if date_column < len(row) else None, workbook.epoch)
            if day is not None:
                value = row[temperature_column] if temperature_column < len(row) else None
                series[day] = as_number(value)
        return series

    actual = read_temperature_block("Actual")
    forecast = read_temperature_block("Forecast - latest")
    previous_forecast = read_temperature_block("Forecast - previous")
    ensemble_min = read_temperature_block("Forecast - ENSAMBLE MIN")
    ensemble_max = read_temperature_block("Forecast - ENSAMBLE MAX")
    normal = read_temperature_block("10_year_normal")

    observed_dates = [report_day - timedelta(days=offset) for offset in range(14, 0, -1)]
    forecast_dates = [report_day + timedelta(days=offset) for offset in range(14)]
    dates = observed_dates + forecast_dates
    observation_values: list[float | None] = []
    previous_forecast_markers: list[float | None] = []
    missing: list[str] = []
    yesterday = report_day - timedelta(days=1)
    for day in observed_dates:
        actual_value = actual.get(day)
        fallback_value = previous_forecast.get(day) if day == yesterday else None
        use_fallback = actual_value is None and fallback_value is not None
        observation_values.append(fallback_value if use_fallback else actual_value)
        previous_forecast_markers.append(fallback_value if use_fallback else None)
        if actual_value is None and not use_fallback:
            missing.append(day.isoformat())
        elif use_fallback:
            LOGGER.info("Using previous-day ECMWF forecast for missing observation: %s", day.isoformat())
    observed_values = observation_values + [None] * 14
    forecast_values = [None] * 14 + [forecast.get(day) for day in forecast_dates]
    ensemble_min_values = [None] * 14 + [ensemble_min.get(day) for day in forecast_dates]
    ensemble_max_values = [None] * 14 + [ensemble_max.get(day) for day in forecast_dates]
    normal_values = [normal.get(day) for day in dates]
    if missing:
        LOGGER.warning("Weather observations unavailable for: %s", ", ".join(missing))
    missing_normal = [day.isoformat() for day, value in zip(dates, normal_values) if value is None]
    if missing_normal:
        LOGGER.warning("Seasonal normal unavailable for: %s", ", ".join(missing_normal))
    return (
        dates,
        observed_values,
        forecast_values,
        ensemble_min_values,
        ensemble_max_values,
        normal_values,
        previous_forecast_markers + [None] * 14,
    )


def render_weather_chart(
    dates: Sequence[date],
    observed: Sequence[float | None],
    forecast: Sequence[float | None],
    ensemble_min: Sequence[float | None],
    ensemble_max: Sequence[float | None],
    normal: Sequence[float | None],
    previous_forecast: Sequence[float | None],
    chart_height: float = 320.0,
) -> str:
    values = [
        value
        for series in (observed, forecast, ensemble_min, ensemble_max, normal, previous_forecast)
        for value in series
        if value is not None
    ]
    if not values:
        return '<div class="chart-empty">Dati meteo non disponibili</div>'
    minimum, maximum = min(values), max(values)
    padding = max(1.0, (maximum - minimum) * 0.12)
    minimum -= padding
    maximum += padding
    width, height, left, right, top, bottom = 960.0, chart_height, 54.0, 16.0, 16.0, 56.0
    plot_width, plot_height = width - left - right, height - top - bottom

    def y_position(value: float) -> float:
        return top + plot_height * (maximum - value) / (maximum - minimum)

    def series_path(series: Sequence[float | None]) -> str:
        path: list[str] = []
        previous_valid = False
        for index, value in enumerate(series):
            if value is None:
                previous_valid = False
                continue
            x = left + plot_width * index / max(1, len(dates) - 1)
            path.append(("L" if previous_valid else "M") + f"{x:.2f},{y_position(value):.2f}")
            previous_valid = True
        return " ".join(path)

    def ensemble_range_path() -> str:
        segments: list[str] = []
        start: int | None = None
        for index in range(len(dates) + 1):
            valid = index < len(dates) and ensemble_min[index] is not None and ensemble_max[index] is not None
            if valid and start is None:
                start = index
            elif not valid and start is not None:
                indices = range(start, index)
                upper = [
                    f"{left + plot_width * point / max(1, len(dates) - 1):.2f},{y_position(ensemble_max[point]):.2f}"
                    for point in indices
                ]
                lower = [
                    f"{left + plot_width * point / max(1, len(dates) - 1):.2f},{y_position(ensemble_min[point]):.2f}"
                    for point in reversed(range(start, index))
                ]
                segments.append("M" + " L".join(upper + lower) + " Z")
                start = None
        return " ".join(segments)

    boundary_x = left + plot_width * 13.5 / max(1, len(dates) - 1)
    grid: list[str] = []
    for step in range(4):
        y = top + plot_height * step / 3
        label = maximum - (maximum - minimum) * step / 3
        grid.append(
            f'<line class="grid-line" x1="{left}" y1="{y:.2f}" x2="{width-right}" y2="{y:.2f}"/>'
            f'<text class="axis-label" x="{left-8}" y="{y+4:.2f}" text-anchor="end">{format_number(label, 0)}°</text>'
        )
    ticks: list[str] = []
    for index, day in enumerate(dates):
        if index % 4 == 0 or index == len(dates) - 1:
            x = left + plot_width * index / max(1, len(dates) - 1)
            ticks.append(f'<text class="axis-label" x="{x:.2f}" y="{height-18}">{day:%d/%m}</text>')
    observed_index = next((i for i in range(len(observed) - 1, -1, -1) if observed[i] is not None), None)
    forecast_index = next((i for i, value in enumerate(forecast) if value is not None), None)

    def point_marker(series: Sequence[float | None], index: int | None, class_name: str) -> str:
        if index is None:
            return ""
        x = left + plot_width * index / max(1, len(dates) - 1)
        return f'<circle class="{class_name}" cx="{x:.2f}" cy="{y_position(series[index]):.2f}" r="5"/>'

    transition = ""
    if observed_index is not None and forecast_index is not None:
        observed_x = left + plot_width * observed_index / max(1, len(dates) - 1)
        forecast_x = left + plot_width * forecast_index / max(1, len(dates) - 1)
        transition = (
            f'<path class="weather-transition" d="M{observed_x:.2f},{y_position(observed[observed_index]):.2f} '
            f'L{forecast_x:.2f},{y_position(forecast[forecast_index]):.2f}"/>'
        )

    return (
        f'<svg class="weather-svg" viewBox="0 0 {width:g} {height:g}" role="img" '
        'aria-label="Temperature giornaliere in Italia, gradi Celsius">'
        f'<rect class="weather-forecast-zone" x="{boundary_x:.2f}" y="{top}" '
        f'width="{width-right-boundary_x:.2f}" height="{plot_height:.2f}" rx="4"/>'
        f'{"".join(grid)}'
        f'<path class="weather-ensemble-range" d="{ensemble_range_path()}"/>'
        f'<path class="weather-actual" d="{series_path(observed)}"/>'
        f'{transition}'
        f'<path class="weather-forecast" d="{series_path(forecast)}"/>'
        f'<path class="weather-normal" d="{series_path(normal)}"/>'
        f'{point_marker(forecast, forecast_index, "weather-forecast-point")}'
        f'<text class="weather-today-label" x="{boundary_x+8:.2f}" y="{top+13:.2f}">OGGI</text>{"".join(ticks)}'
        '</svg>'
    )


def read_comments(workbook: Any) -> dict[str, str | CellRichText]:
    sheet_name = "Comments" if "Comments" in workbook.sheetnames else workbook.sheetnames[0]
    sheet = workbook[sheet_name]
    labels = {
        "andamento prezzi": "price",
        "geopoilitica": "geopolitics",
        "geopolitica": "geopolitics",
        "news commodity": "news",
    }
    comments: dict[str, str | CellRichText] = {}
    for row in range(2, sheet.max_row + 1):
        label = str(sheet.cell(row, 1).value or "").strip().casefold()
        value = sheet.cell(row, 2).value
        text = str(value or "")
        target = labels.get(label)
        if target and text.strip():
            comments[target] = value if isinstance(value, CellRichText) else text.strip()
    return comments


def paragraph_html(text: str | CellRichText) -> str:
    runs = (
        [
            (part.text, bool(part.font and part.font.b))
            if isinstance(part, TextBlock)
            else (str(part), False)
            for part in text
        ]
        if isinstance(text, CellRichText)
        else [(str(text), False)]
    )
    paragraphs: list[list[tuple[str, bool]]] = [[]]
    for content, bold in runs:
        for part in re.split(r"(\r?\n)", content):
            if part in ("\n", "\r\n"):
                paragraphs.append([])
            elif part:
                paragraphs[-1].append((part, bold))

    rendered: list[str] = []
    for paragraph in paragraphs:
        plain_text = "".join(content for content, _ in paragraph)
        start = len(plain_text) - len(plain_text.lstrip())
        end = len(plain_text.rstrip())
        if start >= end:
            continue
        cursor = 0
        fragments: list[str] = []
        for content, bold in paragraph:
            content_end = cursor + len(content)
            left, right = max(cursor, start), min(content_end, end)
            if left < right:
                escaped = safe_text(content[left - cursor : right - cursor])
                fragments.append(f"<strong>{escaped}</strong>" if bold else escaped)
            cursor = content_end
        rendered.append(f"<p>{''.join(fragments)}</p>")
    return "".join(rendered)


def parse_spot_data(
    workbook: Any,
) -> tuple[dict[str, tuple[float, date | None]], dict[str, list[Observation]]]:
    latest_sheet = workbook["PowerSpot_tab"]
    headers = [str(latest_sheet.cell(1, column).value or "").strip().casefold() for column in range(1, 6)]
    if headers != ["name", "ticker", "description", "dt", "value"]:
        raise ReportError(f"PowerSpot_tab headers changed; expected Name, Ticker, Description, DT, Value; found {headers}.")
    latest: dict[str, tuple[float, date | None]] = {}
    for row in latest_sheet.iter_rows(min_row=2, min_col=1, max_col=5, values_only=True):
        name, _, _, raw_day, raw_value = row
        number = as_number(raw_value)
        if not is_missing(name) and number is not None:
            latest[str(name).strip().upper()] = (number, as_date(raw_day, workbook.epoch))

    history_sheet = workbook["PowerSpot_hist"]
    history: dict[str, list[Observation]] = {}
    for column in range(2, history_sheet.max_column + 1):
        name = str(history_sheet.cell(1, column).value or "").strip().upper()
        if not name:
            continue
        observations: list[Observation] = []
        for row in range(4, history_sheet.max_row + 1):
            day = as_date(history_sheet.cell(row, 1).value, workbook.epoch)
            value = as_number(history_sheet.cell(row, column).value)
            if day is not None and value is not None:
                observations.append(Observation(day, value))
        history[name] = sorted(observations, key=lambda item: item.day)
    if latest and all(value == 0 for value, _ in latest.values()):
        LOGGER.warning("All latest Day-Ahead spot values are zero; falling back to the last non-zero historical observations.")
        for name in tuple(latest):
            previous = next((item for item in reversed(history.get(name, [])) if item.value != 0), None)
            if previous is None:
                latest.pop(name)
            else:
                latest[name] = (previous.value, previous.day)
    return latest, history


def load_logo(root: Path) -> str:
    logo_path = root / LOGO_FILE
    try:
        source = logo_path.read_text(encoding="utf-8")
    except (OSError, UnicodeError) as error:
        raise ReportError(f"Could not read the Plenitude logo: {error}") from error
    if "<svg" not in source.casefold() or re.search(r"<(?:script|foreignObject|image)\b", source, re.I):
        raise ReportError("The supplied SVG logo is not a supported inline SVG.")
    return base64.b64encode(source.encode("utf-8")).decode("ascii")


def load_montserrat_fonts(root: Path) -> dict[str, str]:
    configured = os.environ.get("ENMA_MONTSERRAT_DIR")
    directories = [Path(configured).expanduser()] if configured else []
    directories.append(root / "fonts")
    windows_directory = os.environ.get("WINDIR")
    if windows_directory:
        directories.append(Path(windows_directory) / "Fonts")

    missing_by_directory: list[str] = []
    for directory in directories:
        assets: dict[str, str] = {}
        missing: list[str] = []
        for weight, filename in MONTSERRAT_FONT_FILES:
            path = directory / filename
            if not path.is_file():
                missing.append(filename)
                continue
            try:
                content = path.read_bytes()
            except OSError as error:
                raise ReportError(f"Could not read required Montserrat font '{path}': {error}") from error
            if len(content) < 1024 or content[:4] not in (b"\x00\x01\x00\x00", b"OTTO"):
                raise ReportError(f"Montserrat font file is invalid or unsupported: '{path}'.")
            assets[weight] = base64.b64encode(content).decode("ascii")
        if not missing:
            return assets
        missing_by_directory.append(f"{directory}: {', '.join(missing)}")

    expected = ", ".join(filename for _, filename in MONTSERRAT_FONT_FILES)
    checked = "\n".join(f"  - {item}" for item in missing_by_directory) or "  - no font directories were configured"
    raise ReportError(
        "Montserrat is mandatory but could not be embedded. Required font resources: "
        f"{expected}. Checked locations:\n{checked}\nProvide these TTF files in a project 'fonts' folder "
        "or set ENMA_MONTSERRAT_DIR to their directory."
    )


def render_report_html(
    report_day: date,
    generated_at: datetime,
    logo_data: str,
    font_data: dict[str, str],
    comments: dict[str, str | CellRichText],
    kpis: Sequence[dict[str, Any]],
    power_quotes: Sequence[ForwardQuote],
    gas_quotes: Sequence[ForwardQuote],
    spot_values: dict[str, tuple[float, date | None]],
    economic_events: Sequence[dict[str, Any]],
    map_boundaries: dict[str, Any],
    gas_storage: Sequence[dict[str, Any]],
    weather: tuple[
        list[date], list[float | None], list[float | None], list[float | None],
        list[float | None], list[float | None], list[float | None],
    ],
    moving_average: int,
    bollinger_std: float,
) -> str:
    price_commentary = (
        f'<article class="opening-highlight">{paragraph_html(comments["price"])}</article>'
        if comments.get("price")
        else ""
    )
    secondary_editorial = "".join(
        f'<article class="editorial"><h3>{heading}</h3>{paragraph_html(comments[key])}</article>'
        for heading, key in (
            ("Scenario geopolitico", "geopolitics"),
            ("Commodity News", "news"),
        )
        if comments.get(key)
    )
    editorial_html = price_commentary + (f'<div class="editorial-grid">{secondary_editorial}</div>' if secondary_editorial else "")
    if not editorial_html:
        editorial_html = '<p class="empty-note">Commenti editoriali non disponibili.</p>'
    kpi_html = render_kpi_groups(kpis)
    economic_calendar_html = render_economic_calendar(economic_events)
    forward_filter, active_commodity, _ = render_forward_market_filter(power_quotes, gas_quotes)
    power_panel = render_forward_panel("power", power_quotes, report_day, active_commodity)
    gas_panel = render_forward_panel("gas", gas_quotes, report_day, active_commodity)
    weather_svg = (
        f'<div class="weather-view-desktop">{render_weather_chart(*weather)}</div>'
        f'<div class="weather-view-mobile">{render_weather_chart(*weather, chart_height=480.0)}</div>'
    )
    storage_html = render_gas_storage(gas_storage)
    spot_html = render_spot_map(spot_values, map_boundaries)

    css = r"""
:root{--bg:#101713;--panel:#19231d;--panel2:#202c24;--line:#34443a;--ink:#f0f5f1;--muted:#a6b5aa;--green:#32c27d;--yellow:#e4c447;--red:#f07a68;--blue:#70a8d7;--shadow:rgba(0,0,0,.24)}
*{box-sizing:border-box}html{scroll-behavior:smooth}body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.5 Montserrat,"Aptos","Segoe UI",sans-serif;font-variant-numeric:tabular-nums;-webkit-font-smoothing:antialiased}
.topline{height:5px;background:linear-gradient(90deg,#ffcd00 0%,#95b849 48%,#009e62 100%)}.page{max-width:1280px;margin:auto;padding:20px 24px 48px}header{display:flex;align-items:center;justify-content:space-between;gap:18px;padding:12px 0 24px;border-bottom:1px solid var(--line)}.brand{display:flex;align-items:center;gap:18px}.brand img{width:116px;height:58px;object-fit:contain}.brand-label{border-left:1px solid var(--line);padding-left:18px;color:var(--muted);font-size:12px}h1{font-size:26px;line-height:1.15;margin:2px 0 0;font-weight:700}.date-stamp{text-align:right;color:var(--muted);font-size:12px}.date-stamp strong{display:block;color:var(--ink);font-size:15px}
h2{font-size:19px;line-height:1.25;margin:0 0 4px}h3{margin:0;font-size:14px}.section{margin-top:32px}.section-lead{color:var(--muted);font-size:12px;margin:0 0 14px}.editorial-grid{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));border-top:1px solid var(--line);border-bottom:1px solid var(--line)}.editorial{padding:16px 18px 17px 0;min-width:0}.editorial+.editorial{border-left:1px solid var(--line);padding-left:18px}.editorial h3{color:var(--green);margin-bottom:8px}.editorial p{margin:0 0 8px;color:#d2ddd5;font-size:12.5px}.editorial p:last-child{margin-bottom:0}.empty-note,.chart-empty{color:var(--muted);font-size:12px;padding:22px 10px;text-align:center}
.kpi-grid{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:10px}.kpi-card{min-width:0;background:var(--panel);border:1px solid var(--line);border-radius:7px;padding:13px 14px 10px}.kpi-top{display:flex;justify-content:space-between;align-items:flex-start;gap:8px}.kpi-top h3{font-size:13px}.kpi-top span{color:var(--muted);font-size:10px;text-align:right;max-width:55%}.kpi-price{display:flex;align-items:baseline;gap:8px;margin:7px 0 1px}.kpi-price strong{font-size:25px;line-height:1.2}.kpi-price span,.kpi-change{font-size:11px;color:var(--muted)}.kpi-change{display:flex;justify-content:space-between;gap:8px}.kpi-change.up span:first-child{color:var(--green)}.kpi-change.down span:first-child{color:var(--red)}.sparkline{display:block;width:100%;height:72px;margin-top:8px;overflow:visible}.spark-price,.spark-average{fill:none;stroke-width:2}.spark-price{stroke:var(--green)}.spark-average{stroke:var(--yellow);stroke-width:1.3;stroke-dasharray:4 3}.spark-band{fill:rgba(50,194,125,.13);stroke:none}.spark-last{fill:var(--ink);stroke:var(--green);stroke-width:2}.spark-legend{display:flex;gap:12px;color:var(--muted);font-size:9px}.spark-legend i{display:inline-block;width:10px;height:2px;vertical-align:middle;margin-right:4px;background:var(--green)}.spark-legend .legend-average{background:var(--yellow)}.spark-legend .legend-band{height:7px;background:rgba(50,194,125,.25)}
.control-row{display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap;margin:12px 0}.segmented{display:inline-flex;gap:3px;padding:3px;border:1px solid var(--line);background:var(--panel);border-radius:7px}button,select{font:inherit;color:var(--ink)}button{cursor:pointer}.segmented button{border:0;background:transparent;color:var(--muted);border-radius:5px;padding:8px 14px;min-height:40px;font-size:12px;font-weight:600}.segmented button[aria-pressed="true"]{background:var(--green);color:#082116}label{color:var(--muted);font-size:11px}select{background:var(--panel2);border:1px solid var(--line);border-radius:5px;padding:8px 10px;min-height:38px;margin-left:5px}:focus-visible{outline:2px solid var(--yellow);outline-offset:2px}[hidden]{display:none!important}.forward-panel{background:var(--panel);border:1px solid var(--line);border-radius:7px;padding:14px}.curve-controls{display:flex;justify-content:space-between;gap:12px;flex-wrap:wrap}.curve-chart{min-height:210px;margin:6px 0 14px}.curve-view{width:100%;min-height:200px}.curve-svg,.weather-svg{display:block;width:100%;height:auto;overflow:visible}.grid-line{stroke:var(--line);stroke-width:1}.axis-label{fill:var(--muted);font:10px Montserrat,"Aptos","Segoe UI",sans-serif}.curve-line{fill:none;stroke:var(--green);stroke-width:2.5}.curve-point{fill:var(--green);stroke:var(--panel);stroke-width:2}.table-scroll{overflow:auto;overscroll-behavior-x:contain}.data-table{width:100%;border-collapse:collapse;min-width:680px;font-size:11px}.data-table caption{text-align:left;color:var(--muted);padding:3px 0 8px}.data-table th,.data-table td{padding:9px 10px;border-bottom:1px solid var(--line);text-align:left;white-space:nowrap}.data-table th{color:var(--muted);font-weight:600}.data-table td.number{text-align:right;font-weight:600}
.spot-grid{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:8px}.spot-tile{display:grid;grid-template-columns:auto 1fr;align-items:center;column-gap:12px;row-gap:2px;padding:13px;background:var(--panel);border:1px solid var(--line);border-left:4px solid var(--green);border-radius:5px}.spot-tile.mid{border-left-color:var(--yellow)}.spot-tile.high{border-left-color:var(--red)}.spot-tile.missing{border-left-color:var(--muted)}.spot-code{grid-row:span 2;font-size:15px;font-weight:700}.spot-tile strong{font-size:19px}.spot-tile span:not(.spot-code),.spot-tile time{font-size:10px;color:var(--muted)}.spot-tile time{grid-column:2}.scale-legend,.weather-legend{display:flex;gap:16px;flex-wrap:wrap;color:var(--muted);font-size:11px;margin:0 0 10px}.scale-legend i,.weather-legend i{display:inline-block;width:10px;height:10px;border-radius:2px;margin-right:5px;vertical-align:-1px}.sw-low{background:var(--green)}.sw-mid{background:var(--yellow)}.sw-high{background:var(--red)}.weather-card{background:var(--panel);border:1px solid var(--line);border-radius:7px;padding:14px}.weather-actual,.weather-forecast,.weather-normal{fill:none;stroke-width:2.6;stroke-linecap:round;stroke-linejoin:round}.weather-actual{stroke:var(--green)}.weather-forecast{stroke:var(--blue)}.weather-normal{stroke:var(--yellow);stroke-dasharray:6 4}.weather-boundary{stroke:var(--ink);stroke-width:1;stroke-dasharray:3 4;opacity:.65}.footer{margin-top:34px;padding-top:16px;border-top:1px solid var(--line);display:grid;grid-template-columns:1.4fr 1fr;gap:18px;color:var(--muted);font-size:10px}.footer h2{font-size:13px;color:var(--ink);margin-bottom:7px}.footer p{margin:4px 0}.footer strong{color:var(--ink)}.placeholder-note{color:var(--yellow)}
@media(max-width:760px){.page{padding:12px 14px 32px}header{align-items:flex-start}.brand{gap:10px}.brand img{width:86px;height:48px}.brand-label{padding-left:10px;font-size:10px}h1{font-size:21px}.date-stamp{font-size:10px}.editorial-grid{grid-template-columns:1fr}.editorial{padding:12px 0}.editorial+.editorial{border-left:0;border-top:1px solid var(--line);padding-left:0}.kpi-grid{grid-template-columns:repeat(2,minmax(0,1fr));gap:7px}.kpi-card{padding:10px}.kpi-top{display:block}.kpi-top span{display:block;text-align:left;max-width:none;margin-top:2px}.kpi-price strong{font-size:21px}.sparkline{height:58px}.spot-grid{grid-template-columns:repeat(2,minmax(0,1fr))}.forward-panel{padding:10px}.curve-controls{align-items:flex-start}.curve-controls label{display:grid;gap:4px}.curve-controls select{margin:0;max-width:155px}.footer{grid-template-columns:1fr}}
@media(max-width:380px){.page{padding-left:10px;padding-right:10px}.kpi-grid{grid-template-columns:1fr}.kpi-top{display:flex}.spot-grid{grid-template-columns:1fr 1fr}.spot-tile{padding:10px 8px;column-gap:7px}.spot-tile strong{font-size:16px}.brand-label{display:none}}
"""
    css += r"""
:root{--bg:#f3f6f3;--panel:#fff;--panel2:#edf3ee;--line:#d8e2db;--ink:#17231b;--muted:#65736a;--green:#009e62;--green-dark:#006b48;--yellow:#ffcd00;--red:#c94d48;--blue:#287da7;--shadow:rgba(23,34,27,.09)}
html{color-scheme:light}body{background:var(--bg);color:var(--ink)}.topline{height:7px}.page{max-width:1320px;padding:22px 28px 48px}
header.report-header{display:flex;flex-direction:column;align-items:center;justify-content:center;gap:7px;text-align:center;padding:20px 18px 22px;background:linear-gradient(115deg,#006b48 0%,#009e62 62%,#95b849 100%);border:0;border-radius:0 0 12px 12px;color:#fff;box-shadow:0 8px 24px var(--shadow)}.report-header .brand{justify-content:center}.report-header .brand img{width:128px;height:58px}.report-header .header-team{margin:0;color:rgba(255,255,255,.82);font-size:11px}.report-header h1{margin:0;font-size:30px;line-height:1.15;font-weight:700}.report-header .header-date{margin:0;color:#fff;font-size:14px;font-weight:600}.report-header .updated{margin:0;color:rgba(255,255,255,.8);font-size:11px}
h2{font-size:20px}.section{margin-top:34px}.section>h2{display:flex;align-items:center;gap:10px}.section>h2:before{content:"";width:5px;height:21px;border-radius:3px;background:var(--yellow)}.section-lead{color:var(--muted)}
.opening-highlight{margin:12px 0 12px;padding:15px 18px;background:#e6f3eb;border-left:5px solid var(--green);border-radius:0 6px 6px 0;color:#243b2c}.opening-highlight p{margin:0 0 8px;font-size:13px;line-height:1.65}.opening-highlight p:last-child{margin-bottom:0}.editorial-grid{grid-template-columns:1fr 1.35fr;gap:12px;border:0}.editorial{padding:16px 17px;background:#fff;border:1px solid var(--line);border-top:4px solid var(--yellow);border-radius:5px;box-shadow:0 4px 14px rgba(23,34,27,.045)}.editorial+.editorial{padding-left:17px;border-left:1px solid var(--line);border-top-color:#95b849}.editorial h3{margin-bottom:8px;color:var(--green-dark);font-size:12px;text-transform:uppercase}.editorial p{color:#344239;font-size:12.5px;line-height:1.62}
.kpi-family{margin-top:16px}.kpi-family-heading{display:flex;align-items:center;justify-content:space-between;gap:8px;margin-bottom:8px}.kpi-family-heading>h3{margin:0;color:var(--green-dark);font-size:12px;text-transform:uppercase;border-left:4px solid var(--yellow);padding-left:8px}.kpi-scroll-hint{display:none}.kpi-grid{grid-template-columns:repeat(4,minmax(0,1fr));gap:10px}.kpi-card{background:#fff;border:1px solid var(--line);border-top:4px solid var(--green);border-radius:5px;padding:12px 13px 10px;box-shadow:0 4px 14px rgba(23,34,27,.045)}.kpi-top h3{font-size:11px;text-transform:uppercase}.kpi-top span{color:var(--muted)}.kpi-price strong{font-size:23px}.kpi-change.up span:first-child{color:#08784b;font-weight:700}.kpi-change.down span:first-child{color:#bd403a;font-weight:700}.sparkline{height:132px;margin:7px 0 3px}.spark-grid{stroke:#dbe4dd;stroke-width:1}.spark-axis{fill:#637168;font:9px Montserrat,"Aptos","Segoe UI",sans-serif}.spark-axis-title{fill:#425047;font:9px Montserrat,"Aptos","Segoe UI",sans-serif}.spark-price{stroke:#008d57;stroke-width:2.4}.spark-average{stroke:#a78600;stroke-width:1.6;stroke-dasharray:4 3}.spark-band{fill:rgba(0,158,98,.12)}.spark-last{fill:#fff;stroke:#008d57;stroke-width:2}.spark-legend{gap:8px;color:#637168}.spark-legend i{background:#008d57}.spark-legend .legend-average{background:#a78600}.spark-legend .legend-band{background:rgba(0,158,98,.2)}
.segmented{background:#fff;border-color:var(--line)}.segmented button[aria-pressed="true"]{background:var(--green);color:#fff}.forward-panel,.weather-card{background:#fff;border:1px solid var(--line);border-radius:6px;padding:16px;box-shadow:0 4px 14px rgba(23,34,27,.045)}select{background:#fff;color:var(--ink);border-color:var(--line)}.axis-label{fill:#647269}.grid-line{stroke:#d9e3dc}.curve-line{stroke:#008d57;stroke-width:3}.curve-point{fill:#008d57;stroke:#fff}
.data-table th{color:#3f4d43;background:#edf3ee}.data-table td{color:#303b34}.data-table tr:hover td{background:#f5faf6}.table-scroll{border:1px solid var(--line);border-radius:4px}.data-table{min-width:540px}
.geo-map-wrap{background:#e8f1ef;border:1px solid var(--line);border-radius:6px;padding:7px;overflow:hidden}.geo-map{display:block;width:100%;height:auto;max-height:620px}.map-water{fill:#eaf3f3}.map-country{stroke:#fff;stroke-width:1.4;stroke-linejoin:round;vector-effect:non-scaling-stroke}.map-country.context{fill:#e0e8e2;stroke:#c3d0c7;stroke-width:.8}.map-country.target{stroke:#fff;stroke-width:1.8}.map-label rect{fill:#fff;stroke:#aab8ae;stroke-width:1;filter:drop-shadow(0 2px 3px rgba(23,34,27,.18))}.map-label-code{fill:#344239;font:600 19px Montserrat,"Aptos","Segoe UI",sans-serif}.map-label-price{fill:#17231b;font:700 23px Montserrat,"Aptos","Segoe UI",sans-serif}.map-label-date{fill:#58665d;font:17px Montserrat,"Aptos","Segoe UI",sans-serif}.map-legend{display:flex;align-items:center;gap:12px;flex-wrap:wrap;margin-top:8px;color:var(--muted);font-size:10px}.map-scale{display:flex;align-items:center;gap:6px}.map-scale i{display:inline-block;width:116px;height:10px;border:1px solid #c9d4cc;border-radius:6px;background:linear-gradient(90deg,#def1e5,#f5d56a,#d95852)}.map-scale b{color:#3a473e;font-weight:600}.map-scale-note{flex-basis:100%}
.weather-actual{stroke:#008d57}.weather-forecast{stroke:#008d57;stroke-dasharray:7 5;stroke-linecap:round}.weather-normal{stroke:#a78600}.weather-boundary{stroke:#47574c}.weather-legend .sw-forecast{width:18px;height:0;border:0;border-top:2px dashed #008d57;border-radius:0;background:none;vertical-align:middle}.footer{margin-top:30px;padding:18px;background:#e8efea;border:1px solid #dde6df;border-radius:6px;color:#5d6b62}.footer h2{color:var(--green-dark)}.footer strong{color:#28382e}.placeholder-note{color:#7b6300}
@media(max-width:980px){.kpi-grid{grid-template-columns:repeat(3,minmax(0,1fr))}}
@media(max-width:760px){.page{padding:12px 14px 32px}.report-header{padding:15px 12px 17px;border-radius:0 0 9px 9px}.report-header h1{font-size:25px}.report-header .brand img{width:105px;height:48px}.editorial-grid{grid-template-columns:1fr}.editorial+.editorial{padding-left:14px}.kpi-grid{grid-template-columns:repeat(2,minmax(0,1fr));gap:7px}.kpi-card{padding:9px}.kpi-top{display:block}.kpi-top span{display:block;text-align:left;max-width:none;margin-top:2px}.kpi-price strong{font-size:20px}.sparkline{height:122px}.spot-grid{grid-template-columns:repeat(2,minmax(0,1fr))}.forward-panel{padding:10px}.curve-controls{align-items:flex-start}.curve-controls label{display:grid;gap:4px}.curve-controls select{margin:0;max-width:155px}.geo-map-wrap{padding:3px}.map-label-code{font-size:20px}.map-label-price{font-size:24px}.map-label-date{font-size:18px}.footer{grid-template-columns:1fr}}
@media(max-width:390px){.page{padding-left:10px;padding-right:10px}.kpi-grid{grid-template-columns:1fr}.kpi-top{display:flex}.spot-grid{grid-template-columns:1fr}.map-label-code{font-size:23px}.map-label-price{font-size:27px}.map-label-date{font-size:20px}}
body{font-family:Montserrat,sans-serif;font-synthesis:none}
header.report-header{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1.5fr) minmax(0,1fr);grid-template-areas:"logo center update";align-items:center;gap:12px;min-height:132px;padding:20px 24px;text-align:center}
.header-brand{grid-area:logo;justify-self:start}.report-header .brand img{width:164px;height:74px}.header-center{grid-area:center;text-align:center}.report-header .header-team{font-size:11px}.report-header h1{font-size:36px}.report-header .header-date{font-size:14px}.header-update{grid-area:update;justify-self:end;max-width:210px;text-align:right;font-size:12px}
.spark-axis,.spark-axis-title,.axis-label,.map-label-code,.map-label-price,.map-country-code{font-family:Montserrat,sans-serif}.data-table{table-layout:fixed}.data-table th:nth-child(1),.data-table td:nth-child(1){width:23%}.data-table th:nth-child(2),.data-table td:nth-child(2){width:20%}.data-table th:nth-child(3),.data-table td:nth-child(3){width:22%;text-align:center}.data-table th:nth-child(4),.data-table td:nth-child(4){width:20%}.data-table th:nth-child(5),.data-table td:nth-child(5){width:15%}.data-table th:nth-child(n+3),.data-table td.number{text-align:center}.data-table tbody tr:nth-child(even) td{background:#f7faf7}.data-table tbody tr:hover td{background:#edf5ef}.data-table th{padding:11px 9px;border-bottom:1px solid #cbd8cf}.data-table td{padding:11px 9px}.data-table td.number{font-weight:700}
.footer{grid-template-columns:1.2fr 1fr}.contacts{grid-column:1/-1;border-top:1px solid #cbd8cf;padding-top:14px}.contacts h2{margin-bottom:10px}.contacts-grid{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:12px}.contact{min-width:0;display:grid;align-content:start;gap:3px}.contact strong{font-size:11px;color:#2d3d32}.contact a{font-size:10px;color:#006b48;text-decoration-thickness:1px;text-underline-offset:2px;overflow-wrap:anywhere}
@media(max-width:760px){header.report-header{grid-template-columns:1fr;grid-template-areas:"logo" "center" "update";gap:4px;min-height:0;padding:13px 12px 15px}.header-brand,.header-update{justify-self:center}.report-header .brand img{width:132px;height:58px}.report-header h1{font-size:29px}.header-update{max-width:none;text-align:center;font-size:11px}.data-table{min-width:610px}.contacts-grid{grid-template-columns:repeat(2,minmax(0,1fr));gap:12px}}
@media(max-width:390px){.report-header .brand img{width:118px;height:52px}.report-header h1{font-size:27px}.contacts-grid{grid-template-columns:1fr}}
"""
    font_faces = "\n".join(
        f"@font-face{{font-family:Montserrat;font-style:normal;font-weight:{weight};font-display:block;src:url(data:font/ttf;base64,{font_data[weight]}) format('truetype');}}"
        for weight in ("400", "500 600", "700", "800")
    )
    css = font_faces + "\nbody{font-synthesis:none}\n" + css
    css += r"""
header.report-header{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1.45fr) minmax(0,1fr);grid-template-areas:"logo center update";align-items:center;gap:12px;min-height:144px;padding:20px 24px;text-align:center}
.header-brand{grid-area:logo;justify-self:start}.report-header .brand img{width:168px;height:78px}.header-center{grid-area:center;text-align:center}.report-header .header-team{font-size:11px}.report-header h1{font-size:38px;line-height:1.1}.report-header .header-date{font-size:14px}.header-update{grid-area:update;justify-self:end;max-width:220px;text-align:right;font-size:12px;line-height:1.5}
.footer{grid-template-columns:minmax(0,1.2fr) minmax(0,1fr)}.footer>div{min-width:0}.contacts{grid-column:1/-1;min-width:0;border-top:1px solid #cbd8cf;padding-top:14px}.contacts h2{margin-bottom:10px}.contacts-grid{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:12px;min-width:0}.contact{min-width:0;display:grid;align-content:start;gap:3px}.contact strong{font-size:11px;color:#2d3d32}.contact a{font-size:10px;color:#006b48;text-decoration-thickness:1px;text-underline-offset:2px;overflow-wrap:anywhere}
.map-scale.neutral i{background:#f5d56a}.map-scale.no-data i{background:#e2e8e3}.data-table th:nth-child(1),.data-table td:nth-child(1){width:23%}.data-table th:nth-child(2),.data-table td:nth-child(2){width:20%}.data-table th:nth-child(3),.data-table td:nth-child(3){width:22%;text-align:center}.data-table th:nth-child(4),.data-table td:nth-child(4){width:20%}.data-table th:nth-child(5),.data-table td:nth-child(5){width:15%}.data-table th:nth-child(n+3),.data-table td.number{text-align:center}.data-table tbody tr:nth-child(even) td{background:#f7faf7}.data-table tbody tr:hover td{background:#edf5ef}.data-table th{padding:11px 9px;border-bottom:1px solid #cbd8cf}.data-table td{padding:11px 9px}
@media(max-width:760px){header.report-header{grid-template-columns:1fr;grid-template-areas:"logo" "center" "update";gap:4px;min-height:0;padding:13px 12px 15px}.header-brand,.header-update{justify-self:center}.report-header .brand img{width:140px;height:64px}.report-header h1{font-size:30px}.header-update{max-width:none;text-align:center;font-size:11px}.footer{grid-template-columns:minmax(0,1fr)}.contacts-grid{grid-template-columns:repeat(2,minmax(0,1fr));gap:12px}}
@media(max-width:390px){.report-header .brand img{width:124px;height:56px}.report-header h1{font-size:28px}.contacts-grid{grid-template-columns:1fr}}
"""
    css += r"""
:root{--muted:#56615b}
header.report-header .brand img{width:200px;height:auto;max-height:94px;max-width:100%;object-fit:contain}
.opening-highlight{margin:14px 0;padding:16px 20px;background:#edf5ef;border:1px solid #dce9df;border-left:4px solid var(--green);border-radius:0 6px 6px 0;box-shadow:0 3px 12px rgba(23,34,27,.055);color:#24382c}
.opening-highlight p{margin:0 0 9px;font-size:13.5px;font-weight:500;line-height:1.68;color:inherit}
.spark-axis,.axis-label{fill:var(--muted)}.spark-legend,.footer{color:var(--muted)}.disclaimer-note{color:var(--muted)}
.map-label-price{fill:#fff;stroke:#17231b;stroke-width:3px;paint-order:stroke fill;stroke-linejoin:round;font:700 21px Montserrat,sans-serif;letter-spacing:0}
@media(max-width:760px){header.report-header .brand img{width:148px;max-height:69px}.opening-highlight{padding:14px 15px}.map-label-price{font-size:30px;stroke-width:4px}}
@media(max-width:390px){header.report-header .brand img{width:136px;max-height:64px}.map-label-price{font-size:34px}}
@media(max-width:760px){
.header-brand{padding:3px 8px;background:#fff;border-radius:5px;box-shadow:0 2px 7px rgba(23,34,27,.12)}
.curve-chart{min-height:0;margin:6px 0 8px}.curve-view{min-height:0}
.data-table{width:100%;min-width:0;font-size:9px}
.data-table th,.data-table td{padding:6px 2px}
.data-table th{font-size:8px;line-height:1.2;white-space:normal}
.data-table td{font-size:9px;white-space:normal;overflow-wrap:anywhere}
.data-table td:first-child{font-size:8px}
.data-table td:nth-child(4){font-size:8.5px}
.data-table td:nth-child(5){font-size:8px}
.data-table td.number{font-size:10px}
.data-table th:nth-child(1),.data-table td:nth-child(1){width:29%}
.data-table th:nth-child(2),.data-table td:nth-child(2){width:12%}
.data-table th:nth-child(3),.data-table td:nth-child(3){width:14%}
.data-table th:nth-child(4),.data-table td:nth-child(4){width:17%}
.data-table th:nth-child(5),.data-table td:nth-child(5){width:26%}
.curve-legend{gap:8px;font-size:9px}
.editorial p{font-size:13px;line-height:1.58}
}
@media(max-width:390px){.header-brand{padding:2px 6px}.data-table th,.data-table td{padding:5px 1.5px}.data-table,.data-table td{font-size:9px}.data-table th{font-size:8.5px}.data-table td:first-child{font-size:8px}.data-table td:nth-child(4){font-size:8.5px}.data-table td:nth-child(5){font-size:8px}.data-table td.number{font-size:10px}}
@media(min-width:761px){.curve-svg .delivery-label{font-size:13px}.curve-svg .delivery-label.angled{transform-box:fill-box;transform-origin:center;transform:rotate(-35deg)}}
.kpi-top-meta{display:grid;justify-items:end;gap:2px;max-width:60%;text-align:right}
.kpi-top-meta span{display:block;max-width:none;margin:0;text-align:right}
.kpi-top-meta .kpi-delivery{font-size:10px;font-weight:600;line-height:1.2}
.kpi-top-meta .kpi-observation-date{font-size:9px;line-height:1.2;color:var(--muted)}
@media(max-width:760px){.kpi-top{display:flex;align-items:flex-start}.kpi-top-meta{margin-top:0}}
@media(max-width:760px){.kpi-scroll-hint{display:inline-flex;align-items:center;gap:4px;color:var(--muted);font-size:10px;font-weight:600;white-space:nowrap}.kpi-grid{grid-template-columns:none;grid-auto-flow:column;grid-auto-columns:min(80%,340px);gap:8px;overflow-x:auto;overflow-y:hidden;scroll-snap-type:x mandatory;overscroll-behavior-x:contain;padding:2px 2px 9px}.kpi-card{scroll-snap-align:start}}
@media(max-width:760px){.curve-svg .axis-label{font-size:18px}.curve-svg .delivery-label.angled{transform:none}.curve-svg .delivery-label.angled.row-alt{transform:translateY(-32px)}.curve-svg .delivery-label.row-alt{transform:translateY(-32px)}.weather-svg .axis-label{font-size:22px}}
.curve-line.curve-previous{stroke:#778b80;stroke-width:2;stroke-dasharray:7 5}
.curve-point.stale{fill:#fff;stroke:#006b48;stroke-width:2.5}
.data-table td.delta-up{color:#08784b}.data-table td.delta-down{color:#bd403a}
.data-table td.quote-date,.data-table th:nth-child(4){text-align:center}
.curve-legend{display:flex;align-items:center;gap:14px;flex-wrap:wrap;margin:0 2px 10px;color:var(--muted);font-size:10px}
.curve-legend span{display:inline-flex;align-items:center;gap:5px}
.curve-legend i{display:inline-block;width:17px;height:0;border-top:2px solid #008d57}
.curve-legend .curve-key-previous{border-top:2px dashed #778b80}
.curve-legend .curve-key-stale{width:8px;height:8px;border:1.5px solid #006b48;border-radius:50%}
@media(min-width:761px){
.data-table th:nth-child(1),.data-table td:nth-child(1){width:23%}
.data-table th:nth-child(2),.data-table td:nth-child(2){width:12%}
.data-table th:nth-child(3),.data-table td:nth-child(3){width:18%}
.data-table th:nth-child(4),.data-table td:nth-child(4){width:19%}
.data-table th:nth-child(5),.data-table td:nth-child(5){width:22%}
}
.weather-card{padding:10px;background:#fff;border-color:#e4ece6;box-shadow:none}
.weather-view-mobile{display:none}
@media(max-width:760px){.weather-view-desktop{display:none}.weather-view-mobile{display:block}}
.weather-svg .grid-line{stroke:#e8eee9;stroke-width:1}
.weather-forecast-zone{fill:#f1f7f3}
.weather-ensemble-range{fill:rgba(0,158,98,.14);stroke:none}
.weather-actual{stroke:#006b48;stroke-width:3.2}
.weather-forecast{stroke:#009e62;stroke-width:2.8;stroke-dasharray:8 5}
.weather-transition{fill:none;stroke:#009e62;stroke-width:2.8;stroke-dasharray:8 5;stroke-linecap:round}
.weather-normal{stroke:#96a28d;stroke-width:1.8;stroke-dasharray:4 4}
.weather-boundary{stroke:#477c63;stroke-width:1.5;stroke-dasharray:3 4;opacity:1}
.weather-observed-point{fill:#fff;stroke:#006b48;stroke-width:3}
.weather-forecast-point{fill:#009e62;stroke:#fff;stroke-width:2}
.weather-today-label{fill:#006b48;font:700 12px Montserrat,sans-serif}
.weather-legend .sw-low,.weather-legend .sw-mid{width:18px;height:0;border-radius:0;background:none;vertical-align:middle}
.weather-legend .sw-low{border-top:3px solid #006b48}
.weather-legend .sw-mid{border-top:2px dashed #96a28d}
.weather-legend .sw-ensemble{width:18px;height:9px;border:1px solid rgba(0,158,98,.24);border-radius:2px;background:rgba(0,158,98,.14);vertical-align:middle}
.weather-legend .sw-previous{width:8px;height:8px;border:2px solid #778b80;border-radius:50%;background:#fff;vertical-align:middle}
.forward-market-filter{display:grid;gap:7px;margin:12px 0 16px;padding:0;border:0}
.forward-market-filter legend{padding:0 0 6px;color:#425047;font-size:11px;font-weight:700}
.market-filter-row{display:grid;grid-template-columns:58px minmax(0,1fr);align-items:center;gap:10px}
.market-filter-label{color:var(--green-dark);font-size:10px;font-weight:700;text-transform:uppercase}
.market-filter-options{display:flex;align-items:center;gap:6px;flex-wrap:wrap}
.market-radio{display:inline-flex;align-items:center;gap:5px;margin:0;padding:5px 8px;border:1px solid var(--line);border-radius:4px;background:#fff;color:var(--ink);font-size:11px;cursor:pointer}
.market-radio input{width:14px;height:14px;margin:0;accent-color:var(--green)}
.market-radio input:checked+span{color:var(--green-dark);font-weight:700}
.economic-calendar-section{margin-top:24px}
.economic-calendar{border-top:1px solid var(--line);border-bottom:1px solid var(--line);background:#fff}
.economic-calendar>summary{display:flex;align-items:center;gap:12px;min-height:48px;padding:10px 14px;cursor:pointer;list-style:none;color:var(--ink)}
.economic-calendar>summary::-webkit-details-marker{display:none}
.economic-calendar-title{font-size:14px;font-weight:700;color:var(--green-dark)}
.economic-calendar-meta{margin-left:auto;color:var(--muted);font-size:11px}.economic-calendar[open] .economic-calendar-expand-label,.economic-calendar:not([open]) .economic-calendar-collapse-label{display:none}
.economic-calendar-scroll-hint{display:none}
.economic-calendar>summary::after{content:"+";display:grid;place-items:center;width:22px;height:22px;border:1px solid var(--line);border-radius:50%;color:var(--green-dark);font-size:15px;line-height:1}
.economic-calendar[open]>summary::after{content:"−";background:#edf5ef}
.economic-calendar-scroll{max-height:480px;overflow:auto;border-top:1px solid var(--line);overscroll-behavior:contain}
.economic-calendar-table{width:100%;min-width:0;table-layout:fixed;border-collapse:collapse;font-size:10px;font-variant-numeric:tabular-nums}
.economic-calendar-table th,.economic-calendar-table td{padding:8px 5px;border-bottom:1px solid #e6ece7;text-align:center;white-space:normal;overflow-wrap:anywhere;vertical-align:middle}
.economic-calendar-table th:nth-child(1){width:9%}.economic-calendar-table th:nth-child(2){width:5%}.economic-calendar-table th:nth-child(3){width:6%}.economic-calendar-table th:nth-child(4){width:31%}.economic-calendar-table th:nth-child(5){width:8%}.economic-calendar-table th:nth-child(6){width:10%}.economic-calendar-table th:nth-child(7){width:10%}.economic-calendar-table th:nth-child(8){width:10%}.economic-calendar-table th:nth-child(9){width:11%}
.economic-calendar-table th{position:sticky;top:0;background:#edf3ee;color:#425047;font-size:10px;font-weight:700;z-index:1}
.economic-calendar-table tbody tr:nth-child(even){background:#f7faf8}
.economic-calendar-table tbody tr:hover{background:#edf5ef}
.economic-country{display:inline-flex;align-items:center;gap:6px;white-space:nowrap}
.economic-flag{display:inline-flex;align-items:center;justify-content:center;flex:0 0 22px;width:22px;height:15px}
.economic-flag svg{display:block;width:22px;height:15px;border:1px solid #d5ded8;border-radius:2px}
.economic-calendar-table td.actual-above{color:#08784b;font-weight:700}
.economic-calendar-table td.actual-below{color:#bd403a;font-weight:700}
.economic-calendar-table td.actual-equal,.economic-calendar-table td.actual-missing{color:var(--ink)}
.economic-calendar-table .economic-event{line-height:1.35}
.economic-calendar-table td.number{font-weight:600}
.forward-layout{display:grid;grid-template-columns:minmax(0,1.08fr) minmax(0,1fr);align-items:stretch;gap:16px}
.forward-table-side,.forward-chart-side{min-width:0}
.curve-title{margin:0 0 5px;color:#425047;font-size:12px;line-height:1.25;font-weight:700;text-align:center}
.forward-chart-side .curve-chart{margin-top:0}
@media(min-width:901px){.forward-chart-side{display:flex;flex-direction:column}.forward-chart-side .curve-chart{flex:1;min-height:0;margin:0 0 8px}.forward-chart-side .curve-view{min-height:0}}
@media(max-width:900px){.forward-layout{grid-template-columns:minmax(0,1fr);gap:10px}.curve-title{font-size:11px;margin-bottom:3px}}
@media(max-width:760px){
.economic-calendar>summary{flex-wrap:wrap;gap:7px}.economic-calendar-title{font-size:13px}.economic-calendar-meta{margin-left:0;flex:1 1 100%;order:3}
.economic-calendar-scroll-hint{display:block;padding:8px 12px 0;color:var(--muted);font-size:11px;font-weight:600}
.economic-calendar-scroll{width:100%;max-height:none;overflow-x:auto;overflow-y:hidden;overscroll-behavior-x:none;-webkit-overflow-scrolling:touch;scroll-snap-type:x mandatory}
.economic-calendar-table{display:block;width:max-content;min-width:0;font-size:11px}
.economic-calendar-table thead{display:none}
.economic-calendar-table tbody{display:flex;gap:8px;width:max-content}
.economic-calendar-table tr{display:grid;flex:0 0 min(84vw,360px);grid-template-columns:repeat(3,minmax(0,1fr)) minmax(80px,1.4fr);gap:8px;padding:11px;border:1px solid var(--line);border-left:3px solid var(--green);border-radius:5px;background:#fff;scroll-snap-align:start}
.economic-calendar-table td{display:flex;min-width:0;flex-direction:column;gap:2px;padding:0;border:0;text-align:left;white-space:normal;overflow-wrap:anywhere}
.economic-calendar-table td::before{content:attr(data-label);color:var(--muted);font-size:8px;font-weight:700}
.economic-calendar-table td:nth-child(6)::before{white-space:nowrap}
.economic-calendar-table td:nth-child(1){grid-column:4;grid-row:1;align-items:flex-end;text-align:right}
.economic-calendar-table td:nth-child(2){grid-column:3;grid-row:2}
.economic-calendar-table td:nth-child(3){grid-column:4;grid-row:2}
.economic-calendar-table td:nth-child(4){grid-column:1/span 3;grid-row:1;font-size:12px;font-weight:700}
.economic-calendar-table td:nth-child(4)::before,.economic-calendar-table td:nth-child(1)::before{display:none}
.economic-calendar-table td:nth-child(n+5):nth-child(-n+8){padding:5px 4px;background:#f3f6f3;border-radius:3px}
.economic-calendar-table td:nth-child(5){grid-column:1;grid-row:3}
.economic-calendar-table td:nth-child(6){grid-column:2;grid-row:3}
.economic-calendar-table td:nth-child(7){grid-column:3;grid-row:3}
.economic-calendar-table td:nth-child(8){grid-column:4;grid-row:3}
.economic-calendar-table td:nth-child(9){display:block;grid-column:1/span 2;grid-row:2;align-self:start;text-align:left;font-size:9px;color:var(--muted)}
.economic-calendar-table td:nth-child(9)::before{content:"Fonte: ";display:inline;color:var(--muted);font-size:8px;font-weight:700}
.economic-calendar-table .economic-country{white-space:normal;font-weight:600;justify-content:flex-end;gap:3px}
.economic-calendar-table td.number{font-size:10px}
}
@media(min-width:761px){
.geo-map-wrap{max-width:648px;margin-left:auto;margin-right:auto}
.weather-card{max-width:1080px;margin-left:auto;margin-right:auto}
}
.map-scale i{background:linear-gradient(90deg,#e1f1e7,#64b88a,#006b48)}.map-scale.neutral i{background:#64b88a}
.storage-scroll-hint{display:none}.storage-grid{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:22px 14px;max-width:720px;margin:0 auto;padding:8px 0}
.storage-item{min-width:0;text-align:center}.storage-item h3{display:flex;align-items:center;justify-content:center;gap:7px;min-height:44px;font-size:14px;line-height:1.25}.storage-flag svg{display:block;width:30px;height:20px}.storage-flag-code{font-size:11px;color:var(--muted)}
.storage-donut{position:relative;width:min(100%,210px);aspect-ratio:1;margin:4px auto}.storage-donut svg{display:block;width:100%;height:100%}.storage-track,.storage-level{fill:none;stroke-width:16}.storage-track{stroke:#dbe7df}.storage-level{stroke:#009e62}.storage-marker{stroke:#ffcd00;stroke-width:5;stroke-linecap:round}
.storage-center{position:absolute;inset:0;display:flex;flex-direction:column;justify-content:center;align-items:center;gap:4px}.storage-center strong{font-size:25px;line-height:1.2}.storage-center span{font-size:11px;font-weight:600;color:var(--muted)}
.storage-amounts{display:grid;grid-template-columns:1fr 1fr;gap:4px;border-top:1px solid var(--line);padding-top:8px}.storage-amounts div{min-width:0}.storage-amounts strong{display:block;font-size:13px;overflow-wrap:anywhere}.storage-amounts span,.storage-date{font-size:10px;color:var(--muted)}.storage-date{margin-top:5px}
.storage-legend{display:flex;justify-content:center;gap:16px;flex-wrap:wrap;margin:15px 0 0;color:var(--muted);font-size:11px}.storage-legend i{display:inline-block;width:12px;height:4px;margin-right:5px;vertical-align:middle}.storage-key-level{background:#009e62}.storage-key-average{background:#ffcd00}
@media(max-width:760px){.storage-scroll-hint{display:block;margin:0 0 2px;color:var(--muted);font-size:11px;font-weight:600}.storage-grid{grid-template-columns:none;grid-auto-flow:column;grid-auto-columns:min(75%,230px);gap:12px;overflow-x:auto;overscroll-behavior-x:contain;scroll-snap-type:x mandatory;padding:8px 0 12px}.storage-item{scroll-snap-align:start}.storage-item h3{font-size:14px}.storage-donut{width:min(100%,210px)}.storage-center strong{font-size:25px}.storage-center span,.storage-legend,.storage-amounts span,.storage-date{font-size:12px}.storage-amounts strong{font-size:13px}}
@media(max-width:760px){
.kpi-grid,.storage-grid,.economic-calendar-scroll{scrollbar-width:thin;scrollbar-color:#9ca3a0 #e8eee9}
.kpi-grid::-webkit-scrollbar,.storage-grid::-webkit-scrollbar,.economic-calendar-scroll::-webkit-scrollbar{height:5px}
.kpi-grid::-webkit-scrollbar-thumb,.storage-grid::-webkit-scrollbar-thumb,.economic-calendar-scroll::-webkit-scrollbar-thumb{background:#9ca3a0;border-radius:5px}
.kpi-grid::-webkit-scrollbar-track,.storage-grid::-webkit-scrollbar-track,.economic-calendar-scroll::-webkit-scrollbar-track{background:#e8eee9;border-radius:5px}
}
@media(max-width:760px){
body{font-size:15px;line-height:1.55}
.report-header .header-team,.report-header .header-update{font-size:12px}
.section-lead{font-size:14px;line-height:1.5}
.editorial p{font-size:14px}
.kpi-family-heading>h3{font-size:13px}
.kpi-scroll-hint{font-size:12px}
.kpi-card{padding:12px}
.kpi-card .kpi-top h3{font-size:12px}
.kpi-top-meta .kpi-delivery{font-size:12px}
.kpi-top-meta .kpi-observation-date{font-size:11px}
.kpi-price span,.kpi-change{font-size:12px}
.spark-legend{font-size:11px}
.spark-axis,.spark-axis-title{font-size:15px}
.economic-calendar-title{font-size:14px}
.economic-calendar-meta{font-size:12px}
.economic-calendar-table td::before,.economic-calendar-table td:nth-child(9)::before{font-size:11px}
.economic-calendar-table td.number{font-size:12px}
.economic-calendar-table td:nth-child(9){font-size:11px}
.forward-market-filter legend,.market-filter-label,.market-radio,.curve-controls label{font-size:12px}
.data-table,.data-table th,.data-table td{font-size:12px}
.data-table td:first-child,.data-table td:nth-child(4),.data-table td:nth-child(5){font-size:11px}
.data-table td.quote-date,.data-table td.number{font-size:12px}
.data-table caption{font-size:12px}
.curve-title{font-size:13px}
.curve-legend{font-size:12px}
.curve-svg .axis-label{font-size:24px}
.spot-tile span:not(.spot-code),.spot-tile time{font-size:12px}
.map-legend,.map-scale b,.scale-legend,.weather-legend{font-size:12px}
.weather-svg .axis-label{font-size:32px}
.footer,.footer p,.contact strong,.contact a{font-size:12px}
.weather-today-label{font-size:40px}
.data-table th:nth-child(1),.data-table td:nth-child(1){width:18%}
.data-table th:nth-child(2),.data-table td:nth-child(2){width:14%}
.data-table th:nth-child(3),.data-table td:nth-child(3){width:20%}
.data-table th:nth-child(4),.data-table td:nth-child(4){width:23%}
.data-table th:nth-child(5),.data-table td:nth-child(5){width:25%}
.data-table td.quote-date{white-space:nowrap}
}
"""
    def css_attribute_value(value: str) -> str:
        return "".join(
            character
            if character.isascii() and (character.isalnum() or character in "_-")
            else f"\\{ord(character):x} "
            for character in value
        )

    forward_market_rules: list[str] = []
    for commodity, quotes in (("gas", gas_quotes), ("power", power_quotes)):
        markets = ordered_forward_markets(quotes, commodity)
        if not markets:
            continue
        commodity_selector = (
            'body:has(.forward-market-filter input[name="forward-market"]'
            f'[data-commodity="{commodity}"]:checked)'
        )
        panel_id = f"{commodity}-panel"
        other_panel_id = "power-panel" if commodity == "gas" else "gas-panel"
        forward_market_rules.extend(
            (
                f"{commodity_selector} #{panel_id}{{display:block!important}}",
                f"{commodity_selector} #{other_panel_id}{{display:none!important}}",
                f"{commodity_selector} #{panel_id} .curve-view,"
                f"{commodity_selector} #{panel_id} tbody tr{{display:none!important}}",
            )
        )
        for market in markets:
            escaped_market = css_attribute_value(market)
            selected_market = (
                'body:has(.forward-market-filter input[name="forward-market"]'
                f'[data-commodity="{commodity}"][value="{escaped_market}"]:checked)'
            )
            forward_market_rules.extend(
                (
                    f'{selected_market} #{panel_id} .curve-view[data-curve="{escaped_market}"]'
                    "{display:block!important}",
                    f'{selected_market} #{panel_id} tbody tr[data-market="{escaped_market}"]'
                    "{display:table-row!important}",
                )
            )
    if forward_market_rules:
        css += "\n/* CSS fallback for embedded viewers that disable inline scripts. */\n"
        css += "\n".join(forward_market_rules)

    template = r"""<!doctype html>
<html lang="it"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover"><meta name="color-scheme" content="light">
<title>Plenitude Market Monitor · {{DATE_TITLE}}</title>
<style>{{CSS}}</style></head><body><div class="topline"></div><main class="page">
<header class="report-header"><div class="brand header-brand"><img alt="Logo Eni Plenitude" src="data:image/svg+xml;base64,{{LOGO}}"></div><div class="header-center"><p class="header-team">Market Analysis · Energy Management</p><h1>Market Monitor</h1><p class="header-date">{{DATE_LONG}}</p></div><p class="updated header-update">aggiornato il {{UPDATED}}</p></header>
{{ECONOMIC_CALENDAR}}
<section class="section"><h2>Apertura dei mercati</h2><p class="section-lead">Commento della Market Analysis</p>{{EDITORIAL}}</section>
<section class="section"><h2>Indicatori di mercato</h2><p class="section-lead">Ultimo dato e variazione rispetto alla rilevazione precedente · Media mobile {{MA_WINDOW}} osservazioni, bande di Bollinger ±{{BOLLINGER_STD}}σ</p>{{KPIS}}</section>
<section class="section"><h2>Curve forward</h2><p class="section-lead">Prezzi per periodo di consegna · Nei prospetti è riportata soltanto l’ultima quotazione disponibile.</p>{{FORWARD_FILTER}}{{POWER_PANEL}}{{GAS_PANEL}}</section>
<section class="section"><h2>Prezzi Power Day-Ahead in Europa</h2><p class="section-lead">Prezzo, unità e data dell’ultima osservazione disponibile per ciascun Paese.</p>{{SPOT}}</section>
<section class="section"><h2>Stoccaggi gas europei</h2><p class="section-lead">Livello di riempimento, media quinquennale e quantità di gas in stoccaggio.</p>{{GAS_STORAGE}}</section>
<section class="section"><h2>Temperature · Italia</h2><p class="section-lead">Osservazioni fino a ieri, previsione ECMWF a 14 giorni con range ensemble e normale decennale · °C</p><div class="weather-legend"><span><i class="sw-low"></i>Osservato</span><span><i class="sw-forecast"></i>Previsione ECMWF</span><span><i class="sw-ensemble"></i>Range ensemble</span><span><i class="sw-mid"></i>Normale decennale</span></div><div class="weather-card">{{WEATHER}}</div></section>
<footer class="footer">
<div><h2>Note e disclaimer</h2><p class="disclaimer-note">{{DISCLAIMER}}</p><p>Fonte dati: elaborazione di Market Analysis.</p><p>Meteo: ECMWF. Se manca l’osservazione di ieri, viene utilizzata la previsione emessa dal modello il giorno precedente.</p></div>
<div><h2>Lettura e aggiornamento</h2><p>Variazione assoluta: ultimo prezzo meno precedente; variazione percentuale rispetto al precedente. I dati mancanti sono indicati come n.d.; zero è un valore valido.</p><p>Nei forward è mostrata l’ultima quotazione; i periodi sono ordinati per tipologia e in ordine cronologico.</p><p><strong>Aggiornamento report:</strong> {{UPDATED}}<br><strong>Autore:</strong> Market Analysis, Energy Management, EnMa</p></div>
<section class="contacts" aria-labelledby="contacts-title"><h2 id="contacts-title">Contatti</h2><div class="contacts-grid"><div class="contact"><strong>Vaccarone Laura</strong><a href="mailto:laura.vaccarone@eniplenitude.com">laura.vaccarone@eniplenitude.com</a></div><div class="contact"><strong>Villa Lorenzo</strong><a href="mailto:lorenzo.villa@eniplenitude.com">lorenzo.villa@eniplenitude.com</a></div><div class="contact"><strong>Acciarini Giulia Fiorile</strong><a href="mailto:giuliafiorile.acciarini@eniplenitude.com">giuliafiorile.acciarini@eniplenitude.com</a></div><div class="contact"><strong>Morale Mattia</strong><a href="mailto:mattia.morale@eniplenitude.com">mattia.morale@eniplenitude.com</a></div></div></section></footer>
</main><script>
(() => {
    const radios = document.querySelectorAll('input[name="forward-market"]');
    const applyMarket = (market, commodity) => {
        const activePanel = document.getElementById(`${commodity}-panel`);
        document.querySelectorAll('.forward-panel').forEach((panel) => { panel.hidden = panel !== activePanel; });
        activePanel.querySelectorAll('.curve-view').forEach((curve) => { curve.hidden = curve.dataset.curve !== market; });
        activePanel.querySelectorAll('tbody tr').forEach((row) => { row.hidden = row.dataset.market !== market; });
    };
    radios.forEach((radio) => radio.addEventListener('change', () => {
        if (radio.checked) applyMarket(radio.value, radio.dataset.commodity);
    }));
    const initialMarket = document.querySelector('input[name="forward-market"]:checked');
    if (initialMarket) applyMarket(initialMarket.value, initialMarket.dataset.commodity);
    const economicCalendar = document.querySelector('.economic-calendar');
    if (economicCalendar && window.matchMedia('(max-width: 760px)').matches) economicCalendar.removeAttribute('open');
    const editorialGrid = document.querySelector('.editorial-grid');
    const balanceEditorialGrid = () => {
        if (!editorialGrid) return;
        const boxes = editorialGrid.querySelectorAll('.editorial');
        if (boxes.length !== 2) return;
        if (window.matchMedia('(max-width: 760px)').matches) {
            editorialGrid.style.removeProperty('grid-template-columns');
            editorialGrid.style.removeProperty('align-items');
            return;
        }

        const gap = parseFloat(window.getComputedStyle(editorialGrid).columnGap) || 0;
        const available = editorialGrid.clientWidth - gap;
        const minimum = 220;
        if (available < minimum * 2) {
            editorialGrid.style.removeProperty('grid-template-columns');
            editorialGrid.style.removeProperty('align-items');
            return;
        }

        let low = minimum;
        let high = available - minimum;
        editorialGrid.style.alignItems = 'start';
        for (let iteration = 0; iteration < 20; iteration += 1) {
            const firstWidth = (low + high) / 2;
            editorialGrid.style.gridTemplateColumns = `${firstWidth}px ${available - firstWidth}px`;
            if (boxes[0].getBoundingClientRect().height > boxes[1].getBoundingClientRect().height) {
                low = firstWidth;
            } else {
                high = firstWidth;
            }
        }
        const approximateWidth = (low + high) / 2;
        const maximumWidth = available - minimum;
        let balancedWidth = approximateWidth;
        let smallestHeightDifference = Infinity;
        for (let offset = -24; offset <= 24; offset += 1) {
            const firstWidth = Math.max(minimum, Math.min(maximumWidth, approximateWidth + offset));
            editorialGrid.style.gridTemplateColumns = `${firstWidth}px ${available - firstWidth}px`;
            const heightDifference = Math.abs(
                boxes[0].getBoundingClientRect().height - boxes[1].getBoundingClientRect().height
            );
            if (heightDifference < smallestHeightDifference) {
                balancedWidth = firstWidth;
                smallestHeightDifference = heightDifference;
            }
        }
        editorialGrid.style.gridTemplateColumns = `${balancedWidth}px ${available - balancedWidth}px`;
        editorialGrid.style.removeProperty('align-items');
    };
    let editorialBalanceFrame = 0;
    const scheduleEditorialBalance = () => {
        if (editorialBalanceFrame) window.cancelAnimationFrame(editorialBalanceFrame);
        editorialBalanceFrame = window.requestAnimationFrame(() => {
            editorialBalanceFrame = 0;
            balanceEditorialGrid();
        });
    };
    window.addEventListener('resize', scheduleEditorialBalance);
    if (document.fonts && document.fonts.ready) document.fonts.ready.then(scheduleEditorialBalance);
    scheduleEditorialBalance();
})();
</script></body></html>"""
    updated = generated_at.strftime("%d/%m/%Y, %H:%M")
    replacements = {
        "{{DATE_TITLE}}": report_day.strftime("%d/%m/%Y"),
        "{{DATE_LONG}}": safe_text(format_date_long(report_day)),
        "{{UPDATED}}": safe_text(updated),
        "{{LOGO}}": logo_data,
        "{{CSS}}": css,
        "{{EDITORIAL}}": editorial_html,
        "{{ECONOMIC_CALENDAR}}": economic_calendar_html,
        "{{MA_WINDOW}}": str(moving_average),
        "{{BOLLINGER_STD}}": format_number(bollinger_std),
        "{{FORWARD_FILTER}}": forward_filter,
        "{{KPIS}}": kpi_html,
        "{{POWER_PANEL}}": power_panel,
        "{{GAS_PANEL}}": gas_panel,
        "{{SPOT}}": spot_html,
        "{{GAS_STORAGE}}": storage_html,
        "{{WEATHER}}": weather_svg,
        "{{DISCLAIMER}}": safe_text(DISCLAIMER_TEXT),
    }
    for marker, value in replacements.items():
        template = template.replace(marker, value)
    template = template.replace("<strong>PLACEHOLDER:</strong> ", "")
    return template


class ProgressReporter:
    """Print completed processing stages; no browser-side progress is implied."""

    total = 9

    def __init__(self) -> None:
        self.completed = 0

    def advance(self, stage: str) -> None:
        self.completed += 1
        filled = "#" * self.completed
        remaining = "-" * (self.total - self.completed)
        print(f"[{filled}{remaining}] {self.completed}/{self.total} {stage}", file=sys.stderr, flush=True)


def build_report(
    root: Path,
    report_day: date,
    moving_average: int,
    bollinger_std: float,
    progress: ProgressReporter | None = None,
) -> Path:
    progress = progress or ProgressReporter()
    market_path = root / MARKET_WORKBOOK
    comments_path = root / COMMENTS_WORKBOOK
    for path in (market_path, comments_path, root / LOGO_FILE, root / MAP_BOUNDARIES_FILE):
        if not path.is_file():
            raise ReportError(f"Required input file not found: {path.name}")
    font_data = load_montserrat_fonts(root)
    if progress.completed == 0:
        progress.advance("Locating and validating files")

    market_workbook = None
    comments_workbook = None
    try:
        try:
            market_workbook = load_market_workbook(market_path)
        except Exception as error:
            raise ReportError(f"Could not open market-data workbook: {error}") from error
        progress.advance("Reading market-data workbook")

        try:
            comments_workbook = load_workbook(comments_path, data_only=True, rich_text=True)
            comments = read_comments(comments_workbook)
        except Exception as error:
            raise ReportError(f"Could not read editorial-comments workbook: {error}") from error
        progress.advance("Reading editorial comments")

        missing = [name for name in REQUIRED_SHEETS if name not in market_workbook.sheetnames]
        if missing:
            raise ReportError("Market workbook is missing required worksheets: " + ", ".join(missing))
        economic_events = read_economic_calendar(market_workbook)

        kpis: list[dict[str, Any]] = []
        for label, sheet_name, commodity in KPI_SHEET_MAP:
            product, observations = read_history(market_workbook, sheet_name)
            validate_delivery_title(product, sheet_name, report_day)
            if not observations:
                LOGGER.warning("No valid historical observations in %s", sheet_name)
            kpis.append(
                make_kpi(label, product, UNITS[commodity], observations, moving_average, bollinger_std)
            )

        eua_product, eua_history = read_history(market_workbook, "EUA")
        if "DEC" not in eua_product.upper():
            raise ReportError(f"EUA!B1 must name the active December contract; found '{eua_product}'.")
        contract = eua_product.split()[-1]
        eua_label = "EUA " + re.sub(r"(?i)^Dec", "Dec-", contract)
        kpis.insert(2, make_kpi(eua_label, eua_product, UNITS["eua"], eua_history, moving_average, bollinger_std))

        spot_latest, spot_history = parse_spot_data(market_workbook)
        pun_history = spot_history.get("PUN", [])
        kpis.insert(
            6,
            make_kpi("PUN Day-Ahead", "PUN spot", UNITS["power"], pun_history, moving_average, bollinger_std),
        )
        for kpi in kpis:
            if kpi["latest"] is None:
                LOGGER.warning("No valid latest value for KPI %s", kpi["label"])
        progress.advance("Processing historical series and KPIs")

        power_quotes = read_forward_quotes(market_workbook, "PowerFWD_tab", "power")
        gas_quotes = read_forward_quotes(market_workbook, "GasFWD_tab", "gas")
        missing_power_markets = {"IT", "DE", "FR", "ES"} - {quote.market for quote in power_quotes}
        missing_gas_markets = {"PSV", "TTF"} - {quote.market for quote in gas_quotes}
        if missing_power_markets:
            LOGGER.warning("No forward quotes for Power markets: %s", ", ".join(sorted(missing_power_markets)))
        if missing_gas_markets:
            LOGGER.warning("No forward quotes for Gas hubs: %s", ", ".join(sorted(missing_gas_markets)))
        progress.advance("Processing forward curves and tables")

        spot_values = {
            source: spot_latest[source]
            for _, _, source in SPOT_COUNTRIES
            if source in spot_latest
        }
        for _, name, source in SPOT_COUNTRIES:
            if source not in spot_values:
                LOGGER.warning("Day-Ahead spot value unavailable for %s", name)
        map_boundaries = load_map_boundaries(root)
        progress.advance("Processing Day-Ahead prices and map")

        gas_storage = read_gas_storage(market_workbook)
        weather = weather_data(market_workbook, report_day)
        progress.advance("Processing weather data")
        for key in ("price", "geopolitics", "news"):
            if not comments.get(key):
                LOGGER.warning("Editorial text unavailable for section %s", key)
        logo_data = load_logo(root)
        generated_at = datetime.now().astimezone()
        document = render_report_html(
            report_day,
            generated_at,
            logo_data,
            font_data,
            comments,
            kpis,
            power_quotes,
            gas_quotes,
            spot_values,
            economic_events,
            map_boundaries,
            gas_storage,
            weather,
            moving_average,
            bollinger_std,
        )
        progress.advance("Rendering HTML report")
    finally:
        if market_workbook is not None:
            market_workbook.close()
        if comments_workbook is not None:
            comments_workbook.close()

    output_directory = root / OUTPUT_DIR
    output_directory.mkdir(parents=True, exist_ok=True)
    output_path = output_directory / f"{report_day:%Y%m%d}_ENMA_Market_Monitor.html"
    temporary_path = output_path.with_name(output_path.name + ".tmp")
    try:
        temporary_path.write_text(document, encoding="utf-8", newline="\n")
        if not document.startswith("<!doctype html>") or "<html lang=\"it\">" not in document:
            raise ReportError("Generated report failed the basic HTML document checks.")
        temporary_path.replace(output_path)
    except OSError as error:
        temporary_path.unlink(missing_ok=True)
        raise ReportError(f"Could not write report '{output_path.name}': {error}") from error
    progress.advance("Writing and validating output file")
    LOGGER.info("Generated report: %s", output_path)
    return output_path


def parse_arguments(arguments: Sequence[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Generate the daily Italian Plenitude energy-market report.")
    parser.add_argument("--root", type=Path, help="Project folder containing the source workbooks and assets.")
    parser.add_argument(
        "--date",
        type=date.fromisoformat,
        default=date.today(),
        help="Report date in YYYY-MM-DD format (default: today).",
    )
    parser.add_argument(
        "--ma-window", type=int, default=DEFAULT_MA_WINDOW, help="Moving-average/Bollinger window in observations."
    )
    parser.add_argument(
        "--bollinger-std", type=float, default=DEFAULT_BOLLINGER_STD, help="Bollinger standard-deviation multiplier."
    )
    return parser.parse_args(arguments)


def main(arguments: Sequence[str] | None = None) -> int:
    configure_logging()
    args = parse_arguments(arguments)
    if args.ma_window < 1:
        LOGGER.error("--ma-window must be at least 1")
        return 2
    if args.bollinger_std <= 0 or not math.isfinite(args.bollinger_std):
        LOGGER.error("--bollinger-std must be a positive finite number")
        return 2
    try:
        root = discover_project_root(args.root)
        output = build_report(root, args.date, args.ma_window, args.bollinger_std, ProgressReporter())
    except ReportError as error:
        LOGGER.error("%s", error)
        return 1
    except Exception:
        LOGGER.exception("Unexpected report-generation failure")
        return 1
    print(output)
    return 0


if __name__ == "__main__":
    sys.exit(main())