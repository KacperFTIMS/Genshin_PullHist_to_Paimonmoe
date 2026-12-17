"""Unit tests for HoYoverse Wish Log .xlsx and Paimon.moe .xlsx readers/writers."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path

import openpyxl
import pytest

from gentopaimon.constants import PAIMON_EXCEL_INFO_HEADER, PAIMON_EXCEL_VERSION
from gentopaimon.excel_io import (
    ExportWishRow,
    PaimonPullRow,
    read_hoyo_xlsx,
    read_paimon_xlsx,
    write_hoyo_xlsx,
    write_paimon_xlsx,
)


def _build_hoyo_workbook(
    path: Path,
    rows: list[list[object]],
    sheet_name: str = "Wish Log",
    merge_a1_e1: bool = False,
) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name
    ws.cell(row=1, column=1, value="Wish log")
    if merge_a1_e1:
        ws.merge_cells("A1:E1")
    headers = ["No.", "UID", "Wish type", "Wish award", "Wish time"]
    for c_idx, h in enumerate(headers, start=1):
        ws.cell(row=2, column=c_idx, value=h)
    for r_idx, row in enumerate(rows, start=3):
        for c_idx, val in enumerate(row, start=1):
            ws.cell(row=r_idx, column=c_idx, value=val)
    wb.save(path)
    wb.close()


def test_read_hoyo_xlsx_newest_first_reverses_same_second_ten_pull(tmp_path: Path) -> None:
    xlsx = tmp_path / "newest_first.xlsx"
    rows = [
        [1.0, 700000001.0, "Character Event Wish-2", "Cool Steel", datetime(2026, 10, 8, 2, 0, 5)],
        ["No. 2", "700000001.0", "Character Event Wish-2", "Harbinger of Dawn", "2026-10-08 01:59:59"],
        [3, 700000001, "Character Event Wish-2", "Chongyun", "2026-10-08 01:59:59"],
        [4, 700000001, "Character Event Wish-2", "Raven Bow", "2026-10-08 01:59:59"],
    ]
    _build_hoyo_workbook(xlsx, rows, merge_a1_e1=True)

    records, warnings = read_hoyo_xlsx(xlsx)
    assert warnings == []
    assert [r.item_name for r in records] == [
        "Raven Bow",
        "Chongyun",
        "Harbinger of Dawn",
        "Cool Steel",
    ]
    assert all(r.uid == "700000001" for r in records)
    assert records[0].code == "400"
    assert records[0].category == "character-event"


def test_read_hoyo_xlsx_oldest_first_preserves_order(tmp_path: Path) -> None:
    xlsx = tmp_path / "oldest_first.xlsx"
    rows = [
        [1, 700000002, "Novice Wish", "Slingshot", "2026-10-08 01:59:59"],
        [2, 700000002, "Novice Wish", "Noelle", "2026-10-08 01:59:59"],
        [3, 700000002, "Standard Wish", "Debate Club", "2026-10-09 04:12:31"],
    ]
    _build_hoyo_workbook(xlsx, rows)

    records, _ = read_hoyo_xlsx(xlsx)
    assert [r.item_name for r in records] == ["Slingshot", "Noelle", "Debate Club"]
    assert records[0].category == "beginners"
    assert records[0].code == "100"
    assert records[2].category == "standard"
    assert records[2].code == "200"


def test_read_hoyo_xlsx_propagates_merged_cells_and_all_banner_types(tmp_path: Path) -> None:
    xlsx = tmp_path / "merged.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Wish Log"
    ws.cell(1, 1, "Wish log")
    for idx, h in enumerate(["No.", "UID", "Wish type", "Wish award", "Wish time"], start=1):
        ws.cell(2, idx, h)

    data = [
        [1, 700000003, "Chronicled Wish", "Jean", "2026-10-10 05:00:00"],
        [2, None, "Weapon Event Wish", "New Bough", "2026-10-10 04:00:00"],
        [3, None, "Character Event Wish", "Alyosha", "2026-10-10 03:00:00"],
        [4, None, "Character Event Wish-2", "Cool Steel", "2026-10-10 02:00:00"],
        [5, None, "Standard Wish", "Qiqi", "2026-10-10 01:00:00"],
        [6, None, "Novice Wish", "Noelle", "2026-10-10 00:30:00"],
    ]
    for r_idx, row in enumerate(data, start=3):
        for c_idx, val in enumerate(row, start=1):
            ws.cell(r_idx, c_idx, val)
    ws.merge_cells("B3:B8")
    wb.save(xlsx)
    wb.close()

    records, _ = read_hoyo_xlsx(xlsx)
    assert len(records) == 6
    assert all(r.uid == "700000003" for r in records)
    assert [(r.category, r.code) for r in records] == [
        ("beginners", "100"),
        ("standard", "200"),
        ("character-event", "400"),
        ("character-event", "301"),
        ("weapon-event", "302"),
        ("chronicled", "500"),
    ]


def test_read_hoyo_xlsx_rejects_unknown_wish_type_and_xls(tmp_path: Path) -> None:
    xls = tmp_path / "legacy.xls"
    xls.write_text("dummy", encoding="utf-8")
    with pytest.raises(ValueError, match=r"\.xls"):
        read_hoyo_xlsx(xls)

    bad_xlsx = tmp_path / "bad_type.xlsx"
    _build_hoyo_workbook(
        bad_xlsx,
        [[1, 700000001, "Mystery Banner", "Cool Steel", "2026-10-10 01:00:00"]],
    )
    with pytest.raises(ValueError, match="Mystery Banner"):
        read_hoyo_xlsx(bad_xlsx)


def test_write_hoyo_xlsx_roundtrip_layout(tmp_path: Path) -> None:
    out = tmp_path / "exported.xlsx"
    rows = [
        ExportWishRow(
            uid="700000009",
            wish_type="Character Event Wish",
            item_name="Cool Steel",
            dt=datetime(2026, 10, 8, 1, 59, 59),
            time_str="2026-10-08 01:59:59",
            category_rank=0,
            pull_index=0,
        ),
        ExportWishRow(
            uid="700000009",
            wish_type="Character Event Wish",
            item_name="Alyosha",
            dt=datetime(2026, 10, 8, 1, 59, 59),
            time_str="2026-10-08 01:59:59",
            category_rank=0,
            pull_index=1,
        ),
        ExportWishRow(
            uid="700000009",
            wish_type="Weapon Event Wish",
            item_name="New Bough",
            dt=datetime(2026, 10, 9, 4, 13, 14),
            time_str="2026-10-09 04:13:14",
            category_rank=1,
            pull_index=0,
        ),
    ]
    write_hoyo_xlsx(rows, out)

    wb = openpyxl.load_workbook(out)
    ws = wb["Wish Log"]
    assert ws.cell(1, 1).value == "Wish log"
    assert [ws.cell(2, c).value for c in range(1, 6)] == [
        "No.",
        "UID",
        "Wish type",
        "Wish award",
        "Wish time",
    ]
    assert ws.cell(3, 4).value == "New Bough"
    wb.close()

    read_back, _ = read_hoyo_xlsx(out)
    assert [r.item_name for r in read_back] == ["Cool Steel", "Alyosha", "New Bough"]


def test_write_and_read_paimon_xlsx_seven_sheets(tmp_path: Path) -> None:
    out = tmp_path / "paimonmoe.xlsx"
    sheets_data = {
        "character-event": [
            PaimonPullRow(
                item_type="Character",
                name="Columbina",
                time_str="2026-01-19 20:30:02",
                rarity=5,
                pity=78,
                roll_num=1,
                group_num=1,
                banner_name="Astral Actuation",
                part="Wish 2",
                guaranteed="Guaranteed",
                striped=True,
            ),
            PaimonPullRow(
                item_type="Weapon",
                name="Cool Steel",
                time_str="2026-01-19 20:30:05",
                rarity=3,
                pity=1,
                roll_num=2,
                group_num=2,
                banner_name="Somnias a Luna",
                part="",
                guaranteed="",
                striped=False,
            ),
        ],
        "weapon-event": [
            PaimonPullRow(
                item_type="Weapon",
                name="New Bough",
                time_str="2026-01-19 20:33:33",
                rarity=4,
                pity=9,
                roll_num=1,
                group_num=1,
                banner_name="Epitome Invocation",
                part="",
                guaranteed="Won 50/50",
                striped=True,
            ),
        ],
        "standard": [],
        "beginners": [
            PaimonPullRow(
                item_type="Character",
                name="Noelle",
                time_str="2025-03-30 12:00:00",
                rarity=4,
                pity=8,
                roll_num=1,
                group_num=1,
                banner_name="Beginners' Wish",
                part="",
                guaranteed="",
                striped=True,
            ),
        ],
        "chronicled": [
            PaimonPullRow(
                item_type="Character",
                name="Jean",
                time_str="2026-02-25 10:00:00",
                rarity=5,
                pity=40,
                roll_num=1,
                group_num=1,
                banner_name="Ode to the Dawn Breeze",
                part="",
                guaranteed="",
                striped=True,
            ),
        ],
    }
    banner_rows = [("Beginners' Wish", "1999-12-31 17:00:00", "2199-12-31 17:00:00")]
    write_paimon_xlsx(sheets_data, banner_rows, out, export_dt=datetime(2026, 12, 16, 22, 0, 0))

    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames == [
        "Character Event",
        "Weapon Event",
        "Standard",
        "Beginners' Wish",
        "Chronicled Wish",
        "Banner List",
        "Information",
    ]
    ws_ce = wb["Character Event"]
    assert ws_ce.freeze_panes == "A2"
    assert [ws_ce.cell(1, c).value for c in range(1, 11)] == [
        "Type",
        "Name",
        "Time",
        "⭐",
        "Pity",
        "#Roll",
        "Group",
        "Banner",
        "Part",
        "Guaranteed",
    ]
    assert ws_ce.cell(2, 1).fill.fgColor.rgb == "FFEEEEEE"
    assert ws_ce.cell(2, 1).font.color.rgb == "FFCC9832"
    assert ws_ce.cell(3, 1).fill.fgColor.rgb == "FFFFFFFF"

    ws_std = wb["Standard"]
    assert ws_std.max_column == 9

    ws_info = wb["Information"]
    assert ws_info["A1"].value == PAIMON_EXCEL_INFO_HEADER
    assert "A1:B1" in {str(r) for r in ws_info.merged_cells.ranges}
    assert ws_info["B2"].value == PAIMON_EXCEL_VERSION
    assert ws_info["B3"].value == "2026-12-16 22:00:00"
    wb.close()

    pulls, warnings = read_paimon_xlsx(out)
    assert warnings == []
    assert [(p.category, p.code, p.item_name) for p in pulls] == [
        ("character-event", "400", "Columbina"),
        ("character-event", "301", "Cool Steel"),
        ("weapon-event", "302", "New Bough"),
        ("beginners", "100", "Noelle"),
        ("chronicled", "500", "Jean"),
    ]
