"""Read and write HoYoverse Wish Log Excel (.xlsx) and Paimon.moe Excel (.xlsx) files."""

from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from .constants import (
    BANNER_CATEGORIES,
    BANNER_DISPLAY_NAMES,
    DEFAULT_CATEGORY_CODE,
    PAIMON_EXCEL_INFO_HEADER,
    PAIMON_EXCEL_VERSION,
    RATE_TRACKED_CATEGORIES,
    clean_text,
    normalize_wish_type,
)

_NO_ALIASES = {"no.", "no", "#", "index", "number", "num"}
_UID_ALIASES = {"uid", "user id", "user_id", "player id"}
_TYPE_ALIASES = {"wish type", "type", "banner", "gacha type"}
_AWARD_ALIASES = {"wish award", "award", "name", "item", "item name"}
_TIME_ALIASES = {"wish time", "time", "date", "timestamp"}

_DATETIME_FORMATS = (
    "%Y-%m-%d %H:%M:%S",
    "%Y/%m/%d %H:%M:%S",
    "%Y-%m-%dT%H:%M:%S",
    "%d.%m.%Y %H:%M:%S",
    "%Y-%m-%d %H:%M",
    "%Y/%m/%d %H:%M",
)

_THIN_GRAY_SIDE = Side(style="thin", color="FFDDDDDD")
_ROW_BORDER = Border(bottom=_THIN_GRAY_SIDE, left=_THIN_GRAY_SIDE, right=_THIN_GRAY_SIDE)
_FILL_GRAY = PatternFill(fill_type="solid", start_color="FFEEEEEE", end_color="FFEEEEEE")
_FILL_WHITE = PatternFill(fill_type="solid", start_color="FFFFFFFF", end_color="FFFFFFFF")
_FONT_5_STAR = Font(color="FFCC9832", bold=True)
_FONT_4_STAR = Font(color="FF8A6995", bold=True)
_FONT_3_STAR = Font(color="FF000000", bold=False)
_ALIGN_CENTER = Alignment(horizontal="center")
_ALIGN_LEFT = Alignment(horizontal="left")


@dataclass(frozen=True)
class RawWishRecord:
    row_order: int
    no: int | None
    uid: str
    wish_type_raw: str
    category: str
    code: str
    item_name: str
    dt: datetime
    time_str: str


@dataclass(frozen=True)
class ExportWishRow:
    uid: str
    wish_type: str
    item_name: str
    dt: datetime
    time_str: str
    category_rank: int
    pull_index: int


@dataclass(frozen=True)
class PaimonPullRow:
    item_type: str  # "Character" | "Weapon"
    name: str
    time_str: str
    rarity: int
    pity: int
    roll_num: int
    group_num: int
    banner_name: str
    part: str  # "Wish 2" | ""
    guaranteed: str  # "Won 50/50" | "Lost 50/50" | "Guaranteed" | ""
    striped: bool


@dataclass(frozen=True)
class PaimonImportedPull:
    category: str
    code: str
    item_name: str
    dt: datetime
    time_str: str
    pull_index: int


def _clean_cell_str(value: Any) -> str:
    if value is None:
        return ""
    return clean_text(str(value))


def _parse_uid(value: Any) -> str:
    if value is None or isinstance(value, bool):
        return ""
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        return str(int(value)) if value.is_integer() else str(value)
    text = _clean_cell_str(value)
    if text.endswith(".0") and text[:-2].isdigit():
        return text[:-2]
    return text


def _parse_no(value: Any) -> int | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        return int(value) if value.is_integer() else None
    text = _clean_cell_str(value)
    if not text:
        return None
    match = re.search(r"(\d+)", text)
    return int(match.group(1)) if match else None


def _parse_datetime(value: Any) -> datetime:
    if isinstance(value, datetime):
        return value.replace(microsecond=0, tzinfo=None)
    if isinstance(value, date):
        return datetime(value.year, value.month, value.day)
    text = _clean_cell_str(value)
    if not text:
        raise ValueError("Pusta wartość daty (Wish time / Time)")
    for fmt in _DATETIME_FORMATS:
        try:
            return datetime.strptime(text, fmt).replace(microsecond=0)
        except ValueError:
            continue
    try:
        return datetime.fromisoformat(text).replace(microsecond=0, tzinfo=None)
    except ValueError as exc:
        raise ValueError(f"Nieprawidłowy format daty: {text!r}") from exc


def _sheet_to_grid(ws: openpyxl.worksheet.worksheet.Worksheet) -> list[list[Any]]:
    grid = [list(row) for row in ws.iter_rows(values_only=True)]
    if ws.merged_cells.ranges:
        max_rows = len(grid)
        for merged in ws.merged_cells.ranges:
            top_left = ws.cell(row=merged.min_row, column=merged.min_col).value
            for r in range(merged.min_row - 1, min(merged.max_row, max_rows)):
                row = grid[r]
                while len(row) < merged.max_col:
                    row.append(None)
                for c in range(merged.min_col - 1, merged.max_col):
                    if row[c] is None:
                        row[c] = top_left
    return grid


def _detect_header(grid: list[list[Any]]) -> tuple[int, dict[str, int]] | None:
    scan_limit = min(len(grid), 30)
    for row_idx in range(scan_limit):
        row = grid[row_idx]
        col_map: dict[str, int] = {}
        for col_idx, cell in enumerate(row):
            label = _clean_cell_str(cell).lower()
            if not label:
                continue
            if label in _NO_ALIASES and "no" not in col_map:
                col_map["no"] = col_idx
            elif label in _UID_ALIASES and "uid" not in col_map:
                col_map["uid"] = col_idx
            elif label in _TYPE_ALIASES and "type" not in col_map:
                col_map["type"] = col_idx
            elif label in _AWARD_ALIASES and "award" not in col_map:
                col_map["award"] = col_idx
            elif label in _TIME_ALIASES and "time" not in col_map:
                col_map["time"] = col_idx
        if {"type", "award", "time"}.issubset(col_map):
            return row_idx, col_map
    return None


def _get_cell(row: list[Any], idx: int | None) -> Any:
    if idx is None or idx >= len(row):
        return None
    return row[idx]


def read_hoyo_xlsx(path: Path) -> tuple[list[RawWishRecord], list[str]]:
    """Read a HoYoverse Wish Log .xlsx file and return chronologically sorted records."""
    path = Path(path)
    if path.suffix.lower() == ".xls":
        raise ValueError(
            "Format .xls nieobsługiwany. Zapisz plik jako .xlsx."
        )
    if not path.is_file():
        raise FileNotFoundError(f"Brak pliku: {path}")

    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        sheet_names = list(wb.sheetnames)
        wish_log_sheets = [s for s in sheet_names if _clean_cell_str(s).lower() == "wish log"]
        ordered_sheets = wish_log_sheets + [s for s in sheet_names if s not in wish_log_sheets]

        selected_grid: list[list[Any]] | None = None
        header_info: tuple[int, dict[str, int]] | None = None
        selected_sheet_name = ""

        for name in ordered_sheets:
            grid = _sheet_to_grid(wb[name])
            detected = _detect_header(grid)
            if detected is not None:
                selected_grid = grid
                header_info = detected
                selected_sheet_name = name
                break
    finally:
        wb.close()

    if selected_grid is None or header_info is None:
        raise ValueError(
            f"Brak kolumn (Wish type, Wish award, Wish time) w {path.name}."
        )

    header_row_idx, col_map = header_info
    warnings: list[str] = []
    if _clean_cell_str(selected_sheet_name).lower() != "wish log":
        warnings.append(f"Użyto arkusza '{selected_sheet_name}' zamiast 'Wish Log'.")

    records: list[RawWishRecord] = []
    unknown_types: set[str] = set()

    for order_idx, row in enumerate(selected_grid[header_row_idx + 1 :]):
        if not any(cell is not None and _clean_cell_str(cell) != "" for cell in row):
            continue

        raw_type = _clean_cell_str(_get_cell(row, col_map["type"]))
        raw_award = _clean_cell_str(_get_cell(row, col_map["award"]))
        raw_time = _get_cell(row, col_map["time"])

        if not raw_type and not raw_award and raw_time is None:
            continue
        if not raw_type or not raw_award or raw_time is None:
            excel_row_num = header_row_idx + 2 + order_idx
            raise ValueError(
                f"Niekompletny wiersz {excel_row_num} ({selected_sheet_name})."
            )

        mapped = normalize_wish_type(raw_type)
        if mapped is None:
            unknown_types.add(raw_type)
            continue

        category, code = mapped
        dt = _parse_datetime(raw_time)
        time_str = dt.strftime("%Y-%m-%d %H:%M:%S")
        uid = _parse_uid(_get_cell(row, col_map.get("uid")))
        no = _parse_no(_get_cell(row, col_map.get("no")))

        records.append(
            RawWishRecord(
                row_order=order_idx,
                no=no,
                uid=uid,
                wish_type_raw=raw_type,
                category=category,
                code=code,
                item_name=raw_award,
                dt=dt,
                time_str=time_str,
            )
        )

    if unknown_types:
        listed = ", ".join(sorted(unknown_types))
        raise ValueError(f"Nieznany Wish type: {listed}")

    if not records:
        raise ValueError(f"Brak rekordów w {path.name}.")

    desc_transitions = 0
    asc_transitions = 0
    for prev, curr in zip(records, records[1:]):
        if curr.dt < prev.dt:
            desc_transitions += 1
        elif curr.dt > prev.dt:
            asc_transitions += 1

    newest_first = desc_transitions >= asc_transitions
    if newest_first:
        records.sort(key=lambda r: (r.dt, -r.row_order))
    else:
        records.sort(key=lambda r: (r.dt, r.row_order))

    return records, warnings


def write_hoyo_xlsx(rows: list[ExportWishRow], output_path: Path) -> None:
    """Write wish records into a HoYoverse Wish Log .xlsx workbook (newest first)."""
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Wish Log"

    ws.cell(row=1, column=1, value="Wish log").font = Font(bold=True)
    headers = ["No.", "UID", "Wish type", "Wish award", "Wish time"]
    for col_idx, title in enumerate(headers, start=1):
        ws.cell(row=2, column=col_idx, value=title).font = Font(bold=True)

    sorted_rows = sorted(
        rows,
        key=lambda r: (r.dt, r.category_rank, r.pull_index),
        reverse=True,
    )

    for idx, row in enumerate(sorted_rows, start=1):
        excel_row = idx + 2
        ws.cell(row=excel_row, column=1, value=idx)
        uid_val: Any = int(row.uid) if row.uid.isdigit() else row.uid
        ws.cell(row=excel_row, column=2, value=uid_val)
        ws.cell(row=excel_row, column=3, value=row.wish_type)
        ws.cell(row=excel_row, column=4, value=row.item_name)
        ws.cell(row=excel_row, column=5, value=row.time_str)

    widths = {"A": 8, "B": 14, "C": 24, "D": 36, "E": 22}
    for col_letter, width in widths.items():
        ws.column_dimensions[col_letter].width = width

    wb.save(output_path)
    wb.close()


def write_paimon_xlsx(
    sheets_data: dict[str, list[PaimonPullRow]],
    banner_list_rows: list[tuple[str, str, str]],
    output_path: Path,
    export_dt: datetime | None = None,
) -> None:
    """Write a full 7-sheet Paimon.moe Wish History .xlsx workbook."""
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()
    first_sheet = True

    base_widths = {
        "A": 10,
        "B": 34,
        "C": 22,
        "D": 4,
        "E": 6,
        "F": 8,
        "G": 8,
        "H": 32,
        "I": 10,
    }
    base_headers = ["Type", "Name", "Time", "⭐", "Pity", "#Roll", "Group", "Banner", "Part"]

    for category in BANNER_CATEGORIES:
        sheet_title = BANNER_DISPLAY_NAMES[category]
        if first_sheet:
            ws = wb.active
            ws.title = sheet_title
            first_sheet = False
        else:
            ws = wb.create_sheet(title=sheet_title)

        ws.freeze_panes = "A2"
        with_rate = category in RATE_TRACKED_CATEGORIES
        headers = base_headers + (["Guaranteed"] if with_rate else [])
        num_cols = len(headers)

        for col_idx, h_val in enumerate(headers, start=1):
            cell = ws.cell(row=1, column=col_idx, value=h_val)
            cell.font = Font(bold=True)
            if col_idx in (4, 5, 6, 7):
                cell.alignment = _ALIGN_CENTER
            elif col_idx == 3:
                cell.alignment = _ALIGN_LEFT

        for col_letter, width in base_widths.items():
            ws.column_dimensions[col_letter].width = width
        if with_rate:
            ws.column_dimensions["J"].width = 13

        for r_idx, row in enumerate(sheets_data.get(category, []), start=2):
            values: list[Any] = [
                row.item_type,
                row.name,
                row.time_str,
                row.rarity,
                row.pity,
                row.roll_num,
                row.group_num,
                row.banner_name,
                row.part,
            ]
            if with_rate:
                values.append(row.guaranteed)

            fill = _FILL_GRAY if row.striped else _FILL_WHITE
            font = (
                _FONT_5_STAR
                if row.rarity == 5
                else (_FONT_4_STAR if row.rarity == 4 else _FONT_3_STAR)
            )

            for c_idx in range(1, num_cols + 1):
                cell = ws.cell(row=r_idx, column=c_idx, value=values[c_idx - 1])
                cell.fill = fill
                cell.font = font
                cell.border = _ROW_BORDER
                if c_idx == 3:
                    cell.alignment = _ALIGN_LEFT
                    cell.number_format = "yyyy-mm-dd hh:mm:ss"
                elif c_idx in (4, 5, 6, 7):
                    cell.alignment = _ALIGN_CENTER

    # Banner List sheet
    ws_banners = wb.create_sheet(title="Banner List")
    for c_idx, h_val in enumerate(["Name", "Start", "End"], start=1):
        ws_banners.cell(row=1, column=c_idx, value=h_val).font = Font(bold=True)
    ws_banners.column_dimensions["A"].width = 34
    ws_banners.column_dimensions["B"].width = 21
    ws_banners.column_dimensions["C"].width = 21
    for r_idx, (b_name, b_start, b_end) in enumerate(banner_list_rows, start=2):
        ws_banners.cell(row=r_idx, column=1, value=b_name)
        ws_banners.cell(row=r_idx, column=2, value=b_start)
        ws_banners.cell(row=r_idx, column=3, value=b_end)

    # Information sheet
    ws_info = wb.create_sheet(title="Information")
    ws_info.column_dimensions["A"].width = 28
    ws_info.column_dimensions["B"].width = 28
    ws_info.cell(row=1, column=1, value=PAIMON_EXCEL_INFO_HEADER).font = Font(bold=True)
    ws_info.merge_cells("A1:B1")
    ws_info.cell(row=2, column=1, value="Version")
    c_ver = ws_info.cell(row=2, column=2, value=PAIMON_EXCEL_VERSION)
    c_ver.alignment = _ALIGN_LEFT
    ws_info.cell(row=3, column=1, value="Export Date")
    c_exp = ws_info.cell(
        row=3,
        column=2,
        value=(export_dt or datetime.now()).strftime("%Y-%m-%d %H:%M:%S"),
    )
    c_exp.alignment = _ALIGN_LEFT

    wb.save(output_path)
    wb.close()


def read_paimon_xlsx(path: Path) -> tuple[list[PaimonImportedPull], list[str]]:
    """Read a Paimon.moe Wish History .xlsx workbook into chronological pulls per sheet."""
    path = Path(path)
    if path.suffix.lower() == ".xls":
        raise ValueError(
            "Format .xls nieobsługiwany. Zapisz plik jako .xlsx."
        )
    if not path.is_file():
        raise FileNotFoundError(f"Brak pliku: {path}")

    wb = openpyxl.load_workbook(path, data_only=True)
    warnings: list[str] = []
    pulls: list[PaimonImportedPull] = []

    try:
        sheet_by_lower = {_clean_cell_str(s).lower(): s for s in wb.sheetnames}

        info_name = sheet_by_lower.get("information")
        if info_name is None:
            warnings.append("Brak arkusza 'Information'.")
        else:
            a1_val = _clean_cell_str(wb[info_name].cell(row=1, column=1).value)
            if a1_val != PAIMON_EXCEL_INFO_HEADER:
                warnings.append(f"Nieprawidłowy nagłówek Information!A1: {a1_val!r}.")

        for category in BANNER_CATEGORIES:
            display = BANNER_DISPLAY_NAMES[category]
            candidates = [display.lower()]
            if category == "beginners":
                candidates.append("beginners wish")

            sheet_name = None
            for cand in candidates:
                if cand in sheet_by_lower:
                    sheet_name = sheet_by_lower[cand]
                    break
            if sheet_name is None:
                continue

            ws = wb[sheet_name]
            rows = list(ws.iter_rows(values_only=True))
            if not rows:
                continue

            header_map: dict[str, int] = {}
            for col_idx, cell in enumerate(rows[0]):
                lbl = _clean_cell_str(cell).lower()
                if lbl in ("name", "wish award") and "name" not in header_map:
                    header_map["name"] = col_idx
                elif lbl in ("time", "wish time") and "time" not in header_map:
                    header_map["time"] = col_idx
                elif lbl == "part" and "part" not in header_map:
                    header_map["part"] = col_idx

            if not {"name", "time"}.issubset(header_map):
                warnings.append(f"Pominięto arkusz '{sheet_name}' (brak Name/Time).")
                continue

            for idx, row in enumerate(rows[1:]):
                if not any(cell is not None and _clean_cell_str(cell) != "" for cell in row):
                    continue
                name_val = _clean_cell_str(_get_cell(row, header_map["name"]))
                time_val = _get_cell(row, header_map["time"])
                if not name_val and time_val is None:
                    continue
                if not name_val or time_val is None:
                    raise ValueError(f"Niekompletny wiersz {idx + 2} ({sheet_name}).")

                dt = _parse_datetime(time_val)
                time_str = dt.strftime("%Y-%m-%d %H:%M:%S")
                part_val = _clean_cell_str(_get_cell(row, header_map.get("part"))).lower()
                if category == "character-event" and part_val == "wish 2":
                    code = "400"
                else:
                    code = DEFAULT_CATEGORY_CODE[category]

                pulls.append(
                    PaimonImportedPull(
                        category=category,
                        code=code,
                        item_name=name_val,
                        dt=dt,
                        time_str=time_str,
                        pull_index=idx,
                    )
                )
    finally:
        wb.close()

    if not pulls:
        raise ValueError(f"Brak rekordów Paimon.moe w {path.name}.")

    return pulls, warnings


def detect_excel_format(path: Path) -> str:
    """Detect whether an .xlsx file is a 'paimon' or 'hoyo' Wish History workbook."""
    path = Path(path)
    if path.suffix.lower() == ".xls":
        raise ValueError(
            "Format .xls nieobsługiwany. Zapisz plik jako .xlsx."
        )
    if not path.is_file():
        raise FileNotFoundError(f"Brak pliku: {path}")

    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        sheet_by_lower = {_clean_cell_str(s).lower(): s for s in wb.sheetnames}

        info_name = sheet_by_lower.get("information")
        if info_name is not None:
            a1_val = _clean_cell_str(wb[info_name].cell(row=1, column=1).value)
            if a1_val == PAIMON_EXCEL_INFO_HEADER:
                return "paimon"

        paimon_sheet_names = {display.lower() for display in BANNER_DISPLAY_NAMES.values()}
        paimon_sheet_names.add("beginners wish")
        for s_lower, s_real in sheet_by_lower.items():
            if s_lower in paimon_sheet_names:
                first_row = next(wb[s_real].iter_rows(min_row=1, max_row=1, values_only=True), ())
                headers = {_clean_cell_str(c).lower() for c in first_row if c is not None}
                if {"name", "time"}.issubset(headers):
                    return "paimon"

        for name in wb.sheetnames:
            if _detect_header(_sheet_to_grid(wb[name])) is not None:
                return "hoyo"
    finally:
        wb.close()

    raise ValueError(
        f"Nieznany format pliku: {path.name}. Wymagany .xlsx HoYo lub Paimon.moe."
    )
