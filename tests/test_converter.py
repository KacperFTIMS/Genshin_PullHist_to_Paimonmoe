"""Unit tests for HoYoverse .xlsx <-> Paimon.moe .xlsx conversion."""

from __future__ import annotations

from datetime import datetime, timedelta
from pathlib import Path

import openpyxl
import pytest

from gentopaimon.converter import (
    convert_hoyo_to_paimon_xlsx,
    merge_wish_xlsx,
)
from gentopaimon.excel_io import PaimonPullRow, read_paimon_xlsx, write_paimon_xlsx
from gentopaimon.metadata import BannerInfo, GameMetadata, ItemInfo, load_metadata


def _write_hoyo_xlsx(path: Path, rows: list[tuple[int, str, str, str, str]]) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Wish Log"
    ws.cell(1, 1, "Wish log")
    for idx, col_name in enumerate(["No.", "UID", "Wish type", "Wish award", "Wish time"], start=1):
        ws.cell(2, idx, col_name)
    for r_idx, row in enumerate(rows, start=3):
        for c_idx, val in enumerate(row, start=1):
            ws.cell(r_idx, c_idx, val)
    wb.save(path)
    wb.close()


def _synthetic_metadata() -> GameMetadata:
    chars = {
        "columbina": ItemInfo("columbina", "Columbina", 5, "character"),
        "ineffa": ItemInfo("ineffa", "Ineffa", 5, "character"),
        "tighnari": ItemInfo("tighnari", "Tighnari", 5, "character"),
        "alyosha": ItemInfo("alyosha", "Alyosha", 4, "character"),
        "fischl": ItemInfo("fischl", "Fischl", 4, "character"),
        "noelle": ItemInfo("noelle", "Noelle", 4, "character"),
    }
    weaps = {
        "nocturnes_curtain_call": ItemInfo(
            "nocturnes_curtain_call", "Nocturne's Curtain Call", 5, "weapon"
        ),
        "amos_bow": ItemInfo("amos_bow", "Amos' Bow", 5, "weapon"),
        "new_bough": ItemInfo("new_bough", "New Bough", 4, "weapon"),
        "cool_steel": ItemInfo("cool_steel", "Cool Steel", 3, "weapon"),
        "slingshot": ItemInfo("slingshot", "Slingshot", 3, "weapon"),
    }
    banners = {
        "beginners": [
            BannerInfo("Beginners' Wish", "2000-01-01 00:00:00", "2200-01-01 00:00:00")
        ],
        "standard": [
            BannerInfo("Wanderlust Invocation", "2000-01-01 00:00:00", "2200-01-01 00:00:00")
        ],
        "characters": [
            BannerInfo(
                name="Somnias a Luna",
                image=1,
                # UTC+8 start 11:00 -> Europe (UTC+1) start 04:00 (diff = 7h)
                start="2026-01-19 11:00:00",
                end="2026-02-09 17:59:59",
                timezone_dependent=True,
                timezone_dependent_end=False,
                featured=("columbina", "ineffa"),
                featured_rare=("alyosha",),
                version="6.3",
            )
        ],
        "weapons": [
            BannerInfo(
                name="Epitome Invocation",
                image=1,
                start="2026-01-19 11:00:00",
                end="2026-02-09 17:59:59",
                timezone_dependent=True,
                timezone_dependent_end=False,
                featured=("nocturnes_curtain_call",),
                featured_rare=("new_bough",),
                version="6.3",
            )
        ],
        "chronicled": [
            BannerInfo(
                name="Chronicled Test",
                image=1,
                start="2026-01-19 11:00:00",
                end="2026-02-09 17:59:59",
                featured=("tighnari",),
                featured_rare=("fischl",),
            )
        ],
    }
    return GameMetadata(
        updated_at="2026-12-16T00:00:00Z",
        source="synthetic",
        characters=chars,
        weapons=weaps,
        banners=banners,
        banners_dual={"Somnias a Luna 1": "Astral Actuation"},
    )


def test_hoyo_to_paimon_pity_roll_group_dual_and_5050(tmp_path: Path) -> None:
    meta = _synthetic_metadata()
    hoyo_xlsx = tmp_path / "hoyo.xlsx"
    paimon_xlsx = tmp_path / "paimon.xlsx"

    # Chronological Character Event draws:
    # 1-2: two 3* sharing timestamp 04:05:00 -> Group 1, #Roll 1..2, pity 1
    # 3: Tighnari (5*, standard loss) at 04:06:00 -> Group 2, #Roll 3, pity 3, Lost 50/50
    # 4: Fischl (4*, off-banner loss) at 04:07:00 -> Group 3, #Roll 4, pity 4 (NOT reset by 5*!), Lost 50/50
    # 5: Ineffa (5*, featured on Wish 2 '400') at 04:08:00 -> Group 4, #Roll 5, pity 2, Banner 'Astral Actuation', Part 'Wish 2', Guaranteed
    # 6: Alyosha (4*, featured while guaranteed) at 04:09:00 -> Group 5, #Roll 6, pity 2, Guaranteed
    # 7: Columbina (5*, featured win) at 04:10:00 -> Group 6, #Roll 7, pity 2, Won 50/50
    # Weapon Event:
    # 8: Amos' Bow (5*, off-banner) -> Lost 50/50
    # 9: New Bough (4*, featured) -> Won 50/50
    # 10: Nocturne's Curtain Call (5*, featured while guaranteed) -> Guaranteed
    # Novice & Chronicled:
    # 11: Noelle (Novice Wish -> Beginners' Wish)
    # 12: Tighnari (Chronicled Wish -> Chronicled Wish)
    chronological = [
        ("700000123", "Character Event Wish", "Cool Steel", "2026-01-19 04:05:00"),
        ("700000123", "Character Event Wish", "Slingshot", "2026-01-19 04:05:00"),
        ("700000123", "Character Event Wish", "Tighnari", "2026-01-19 04:06:00"),
        ("700000123", "Character Event Wish", "Fischl", "2026-01-19 04:07:00"),
        ("700000123", "Character Event Wish-2", "Ineffa", "2026-01-19 04:08:00"),
        ("700000123", "Character Event Wish", "Alyosha", "2026-01-19 04:09:00"),
        ("700000123", "Character Event Wish", "Columbina", "2026-01-19 04:10:00"),
        ("700000123", "Weapon Event Wish", "Amos' Bow", "2026-01-19 04:12:00"),
        ("700000123", "Weapon Event Wish", "New Bough", "2026-01-19 04:13:00"),
        ("700000123", "Weapon Event Wish", "Nocturne's Curtain Call", "2026-01-19 04:14:00"),
        ("700000123", "Novice Wish", "Noelle", "2026-01-19 04:15:00"),
        ("700000123", "Chronicled Wish", "Tighnari", "2026-01-19 04:16:00"),
    ]
    newest_first = [
        (idx + 1, uid, wtype, item, ts)
        for idx, (uid, wtype, item, ts) in enumerate(reversed(chronological))
    ]
    _write_hoyo_xlsx(hoyo_xlsx, newest_first)

    summary = convert_hoyo_to_paimon_xlsx(hoyo_xlsx, paimon_xlsx, meta)
    assert summary.server == "Europe"
    assert summary.uid == "700000123"
    assert summary.total_output_pulls == 12
    assert any("Chronicled Wish" in w for w in summary.warnings)

    wb = openpyxl.load_workbook(paimon_xlsx, data_only=True)
    ws_ce = wb["Character Event"]
    ce_rows = list(ws_ce.iter_rows(min_row=2, values_only=True))
    assert ce_rows == [
        ("Weapon", "Cool Steel", "2026-01-19 04:05:00", 3, 1, 1, 1, "Somnias a Luna", None, None),
        ("Weapon", "Slingshot", "2026-01-19 04:05:00", 3, 1, 2, 1, "Somnias a Luna", None, None),
        ("Character", "Tighnari", "2026-01-19 04:06:00", 5, 3, 3, 2, "Somnias a Luna", None, "Lost 50/50"),
        ("Character", "Fischl", "2026-01-19 04:07:00", 4, 4, 4, 3, "Somnias a Luna", None, "Lost 50/50"),
        ("Character", "Ineffa", "2026-01-19 04:08:00", 5, 2, 5, 4, "Astral Actuation", "Wish 2", "Guaranteed"),
        ("Character", "Alyosha", "2026-01-19 04:09:00", 4, 2, 6, 5, "Somnias a Luna", None, "Guaranteed"),
        ("Character", "Columbina", "2026-01-19 04:10:00", 5, 2, 7, 6, "Somnias a Luna", None, "Won 50/50"),
    ]

    ws_we = wb["Weapon Event"]
    we_rows = list(ws_we.iter_rows(min_row=2, values_only=True))
    assert we_rows == [
        ("Weapon", "Amos' Bow", "2026-01-19 04:12:00", 5, 1, 1, 1, "Epitome Invocation", None, "Lost 50/50"),
        ("Weapon", "New Bough", "2026-01-19 04:13:00", 4, 2, 2, 2, "Epitome Invocation", None, "Won 50/50"),
        ("Weapon", "Nocturne's Curtain Call", "2026-01-19 04:14:00", 5, 2, 3, 3, "Epitome Invocation", None, "Guaranteed"),
    ]

    ws_beg = wb["Beginners' Wish"]
    assert list(ws_beg.iter_rows(min_row=2, values_only=True)) == [
        ("Character", "Noelle", "2026-01-19 04:15:00", 4, 1, 1, 1, "Beginners' Wish", None),
    ]

    ws_chr = wb["Chronicled Wish"]
    assert list(ws_chr.iter_rows(min_row=2, values_only=True)) == [
        ("Character", "Tighnari", "2026-01-19 04:16:00", 5, 1, 1, 1, "Chronicled Test", None),
    ]
    wb.close()


def test_timezone_shift_differs_between_europe_and_america(tmp_path: Path) -> None:
    meta = _synthetic_metadata()
    xlsx = tmp_path / "tz.xlsx"
    # At 2026-01-18 23:00:00:
    # America (-5, diff=13h): banner started 11:00 - 13h = Jan 18 22:00 -> matches cleanly.
    # Europe (+1, diff=7h): banner starts Jan 19 04:00 -> triggers fallback warning.
    _write_hoyo_xlsx(
        xlsx,
        [(1, "600000001", "Character Event Wish", "Columbina", "2026-01-18 23:00:00")],
    )
    out_us = tmp_path / "us_paimon.xlsx"
    summary_us = convert_hoyo_to_paimon_xlsx(xlsx, out_us, meta)
    assert summary_us.server == "America"
    assert summary_us.warnings == []
    wb_us = openpyxl.load_workbook(out_us, data_only=True)
    assert wb_us["Character Event"].cell(2, 10).value == "Won 50/50"
    wb_us.close()

    out_eu = tmp_path / "eu_paimon.xlsx"
    summary_eu = convert_hoyo_to_paimon_xlsx(xlsx, out_eu, meta, server_override="Europe")
    assert summary_eu.server == "Europe"
    assert len(summary_eu.warnings) == 1


def test_unknown_item_raises_helpful_error(tmp_path: Path) -> None:
    meta = _synthetic_metadata()
    xlsx = tmp_path / "unknown.xlsx"
    _write_hoyo_xlsx(
        xlsx,
        [(1, "700000123", "Character Event Wish", "Nonexistent Sword", "2026-01-19 04:05:00")],
    )
    with pytest.raises(ValueError, match="Nonexistent Sword") as excinfo:
        convert_hoyo_to_paimon_xlsx(xlsx, tmp_path / "out.xlsx", meta)
    assert "Aktualizuj" in str(excinfo.value)


def test_full_roundtrip_excel_to_excel_with_bundled_metadata(tmp_path: Path) -> None:
    meta = load_metadata()
    assert meta.lookup_by_name("Alyosha") is not None
    assert meta.lookup_by_name("New Bough") is not None
    assert len(meta.banners_dual) >= 80

    base_time = datetime(2026, 1, 19, 20, 30, 0)
    ten_pull = [
        "Cool Steel",
        "Slingshot",
        "Alyosha",
        "Cool Steel",
        "Cool Steel",
        "Cool Steel",
        "Cool Steel",
        "Columbina",
        "Cool Steel",
        "Cool Steel",
    ]
    all_chronological = [
        ("705000001", "Character Event Wish", item, base_time.strftime("%Y-%m-%d %H:%M:%S"))
        for item in ten_pull
    ]
    all_chronological.append(
        ("705000001", "Character Event Wish-2", "Ineffa", (base_time + timedelta(seconds=10)).strftime("%Y-%m-%d %H:%M:%S"))
    )
    all_chronological.append(
        ("705000001", "Weapon Event Wish", "New Bough", (base_time + timedelta(seconds=20)).strftime("%Y-%m-%d %H:%M:%S"))
    )
    all_chronological.append(
        ("705000001", "Standard Wish", "Qiqi", (base_time + timedelta(seconds=30)).strftime("%Y-%m-%d %H:%M:%S"))
    )
    all_chronological.append(
        ("705000001", "Novice Wish", "Noelle", (base_time + timedelta(seconds=40)).strftime("%Y-%m-%d %H:%M:%S"))
    )
    all_chronological.append(
        ("705000001", "Chronicled Wish", "Jean", (base_time + timedelta(seconds=50)).strftime("%Y-%m-%d %H:%M:%S"))
    )

    newest_first = [
        (i + 1, uid, wt, item, ts)
        for i, (uid, wt, item, ts) in enumerate(reversed(all_chronological))
    ]
    src_hoyo = tmp_path / "src_hoyo.xlsx"
    paimon_1 = tmp_path / "paimon_1.xlsx"
    paimon_2 = tmp_path / "paimon_2.xlsx"

    _write_hoyo_xlsx(src_hoyo, newest_first)

    summary = convert_hoyo_to_paimon_xlsx(src_hoyo, paimon_1, meta)
    assert summary.total_output_pulls == 15

    # Verify read_paimon_xlsx reads back all 15 pulls in exact chronological order and codes
    imported, warnings = read_paimon_xlsx(paimon_1)
    assert any("Information" not in w for w in warnings) or warnings == []
    assert len(imported) == 15
    assert [(p.category, p.code, p.item_name, p.time_str) for p in imported] == [
        ("character-event", "301", item, base_time.strftime("%Y-%m-%d %H:%M:%S"))
        for item in ten_pull
    ] + [
        ("character-event", "400", "Ineffa", (base_time + timedelta(seconds=10)).strftime("%Y-%m-%d %H:%M:%S")),
        ("weapon-event", "302", "New Bough", (base_time + timedelta(seconds=20)).strftime("%Y-%m-%d %H:%M:%S")),
        ("standard", "200", "Qiqi", (base_time + timedelta(seconds=30)).strftime("%Y-%m-%d %H:%M:%S")),
        ("beginners", "100", "Noelle", (base_time + timedelta(seconds=40)).strftime("%Y-%m-%d %H:%M:%S")),
        ("chronicled", "500", "Jean", (base_time + timedelta(seconds=50)).strftime("%Y-%m-%d %H:%M:%S")),
    ]

    # Merging HoYo source with generated Paimon.moe workbook deduplicates all 15 pulls identically
    merge_summary = merge_wish_xlsx(src_hoyo, paimon_1, paimon_2, meta)
    assert merge_summary.deduplicated_pulls == 15
    assert merge_summary.total_output_pulls == 15

    wb1 = openpyxl.load_workbook(paimon_1, data_only=True)
    wb2 = openpyxl.load_workbook(paimon_2, data_only=True)
    for sheet in ("Character Event", "Weapon Event", "Standard", "Beginners' Wish", "Chronicled Wish"):
        assert list(wb2[sheet].iter_rows(values_only=True)) == list(
            wb1[sheet].iter_rows(values_only=True)
        )
    wb1.close()
    wb2.close()


def test_hoyo_sql_escaped_double_apostrophes(tmp_path: Path) -> None:
    meta = load_metadata()
    hoyo_xlsx = tmp_path / "escaped_quotes.xlsx"
    paimon_xlsx = tmp_path / "escaped_quotes_paimon.xlsx"

    items_with_double_apostrophes = [
        "Amos'' Bow",
        "Dragon''s Bane",
        "Kagura''s Verity",
        "Lion''s Roar",
        "Mouun''s Moon",
        "Sharpshooter''s Oath",
        "Wavebreaker''s Fin",
        "Xiphos'' Moonlight",
    ]
    base_time = datetime(2026, 1, 19, 20, 30, 0)
    newest_first = [
        (
            idx + 1,
            "705000001",
            "Weapon Event Wish",
            item,
            (base_time + timedelta(seconds=len(items_with_double_apostrophes) - idx)).strftime(
                "%Y-%m-%d %H:%M:%S"
            ),
        )
        for idx, item in enumerate(reversed(items_with_double_apostrophes))
    ]
    _write_hoyo_xlsx(hoyo_xlsx, newest_first)

    summary = convert_hoyo_to_paimon_xlsx(hoyo_xlsx, paimon_xlsx, meta)
    assert summary.total_output_pulls == 8

    wb = openpyxl.load_workbook(paimon_xlsx, data_only=True)
    names = [row[1] for row in wb["Weapon Event"].iter_rows(min_row=2, values_only=True)]
    wb.close()

    assert names == [
        "Amos' Bow",
        "Dragon's Bane",
        "Kagura's Verity",
        "Lion's Roar",
        "Mouun's Moon",
        "Sharpshooter's Oath",
        "Wavebreaker's Fin",
        "Xiphos' Moonlight",
    ]


def test_merge_hoyo_and_paimon_with_overlap_and_ten_pull_duplicates(tmp_path: Path) -> None:
    meta = load_metadata()
    hoyo_old = tmp_path / "hoyo_old.xlsx"
    paimon_new_src_hoyo = tmp_path / "paimon_new_src.xlsx"
    paimon_new = tmp_path / "paimon_new.xlsx"
    merged_out = tmp_path / "merged.xlsx"

    # Older HoYo file: 10-pull at 20:30:00 (with duplicate Cool Steels + Alyosha) + Amos'' Bow at 20:31:00
    t0 = datetime(2026, 1, 19, 20, 30, 0)
    older_chronological = [
        ("705000001", "Character Event Wish", "Cool Steel", t0.strftime("%Y-%m-%d %H:%M:%S")),
        ("705000001", "Character Event Wish", "Cool Steel", t0.strftime("%Y-%m-%d %H:%M:%S")),
        ("705000001", "Character Event Wish", "Alyosha", t0.strftime("%Y-%m-%d %H:%M:%S")),
        ("705000001", "Character Event Wish", "Cool Steel", t0.strftime("%Y-%m-%d %H:%M:%S")),
        ("705000001", "Weapon Event Wish", "Amos'' Bow", (t0 + timedelta(seconds=60)).strftime("%Y-%m-%d %H:%M:%S")),
    ]
    _write_hoyo_xlsx(
        hoyo_old,
        [(i + 1, uid, wt, it, ts) for i, (uid, wt, it, ts) in enumerate(reversed(older_chronological))],
    )

    # Newer Paimon.moe file overlaps on Amos' Bow (20:31:00) and adds Columbina (20:32:00) + Waveriding Whirl (20:33:00)
    newer_chronological = [
        ("705000001", "Weapon Event Wish", "Amos' Bow", (t0 + timedelta(seconds=60)).strftime("%Y-%m-%d %H:%M:%S")),
        ("705000001", "Character Event Wish", "Columbina", (t0 + timedelta(seconds=120)).strftime("%Y-%m-%d %H:%M:%S")),
        ("705000001", "Weapon Event Wish", "Waveriding Whirl", (t0 + timedelta(seconds=180)).strftime("%Y-%m-%d %H:%M:%S")),
    ]
    _write_hoyo_xlsx(
        paimon_new_src_hoyo,
        [(i + 1, uid, wt, it, ts) for i, (uid, wt, it, ts) in enumerate(reversed(newer_chronological))],
    )
    convert_hoyo_to_paimon_xlsx(paimon_new_src_hoyo, paimon_new, meta)

    summary = merge_wish_xlsx(hoyo_old, paimon_new, merged_out, meta)
    assert summary.direction == "merge_to_paimon"
    assert summary.file1_format == "hoyo"
    assert summary.file2_format == "paimon"
    assert summary.file1_pulls == 5
    assert summary.file2_pulls == 3
    assert summary.deduplicated_pulls == 1
    assert summary.total_output_pulls == 7
    assert summary.server == "Europe"

    wb = openpyxl.load_workbook(merged_out, data_only=True)
    ce_rows = list(wb["Character Event"].iter_rows(min_row=2, values_only=True))
    # Both Cool Steels in the 10-pull preserved, plus Columbina reaches pity=5 continuous from earlier pulls!
    assert [(r[1], r[4], r[5], r[6]) for r in ce_rows] == [
        ("Cool Steel", 1, 1, 1),
        ("Cool Steel", 1, 2, 1),
        ("Alyosha", 3, 3, 1),
        ("Cool Steel", 1, 4, 1),
        ("Columbina", 5, 5, 2),
    ]
    we_rows = list(wb["Weapon Event"].iter_rows(min_row=2, values_only=True))
    assert [(r[1], r[9]) for r in we_rows] == [
        ("Amos' Bow", "Lost 50/50"),
        ("Waveriding Whirl", "Won 50/50"),
    ]
    wb.close()


def test_merge_two_paimon_files_fills_middle_gap_and_is_order_independent(tmp_path: Path) -> None:
    meta = _synthetic_metadata()
    paimon_a = tmp_path / "paimon_a.xlsx"
    paimon_b = tmp_path / "paimon_b.xlsx"
    merged_ab = tmp_path / "merged_ab.xlsx"
    merged_ba = tmp_path / "merged_ba.xlsx"

    def _p_row(item_type: str, name: str, ts: str, rarity: int) -> PaimonPullRow:
        return PaimonPullRow(
            item_type=item_type,
            name=name,
            time_str=ts,
            rarity=rarity,
            pity=1,
            roll_num=1,
            group_num=1,
            banner_name="Somnias a Luna",
            part="",
            guaranteed="",
            striped=True,
        )

    # File A has early (04:05:00) and late (04:15:00) pulls; File B fills the middle (04:10:00)
    write_paimon_xlsx(
        {
            "character-event": [
                _p_row("Weapon", "Cool Steel", "2026-01-19 04:05:00", 3),
                _p_row("Character", "Columbina", "2026-01-19 04:15:00", 5),
            ]
        },
        [],
        paimon_a,
    )
    write_paimon_xlsx(
        {
            "character-event": [
                _p_row("Character", "Tighnari", "2026-01-19 04:10:00", 5),
            ]
        },
        [],
        paimon_b,
    )

    s_ab = merge_wish_xlsx(paimon_a, paimon_b, merged_ab, meta, server_override="Europe")
    s_ba = merge_wish_xlsx(paimon_b, paimon_a, merged_ba, meta, server_override="Europe")
    assert s_ab.total_output_pulls == 3
    assert s_ba.total_output_pulls == 3

    wb_ab = openpyxl.load_workbook(merged_ab, data_only=True)
    wb_ba = openpyxl.load_workbook(merged_ba, data_only=True)
    rows_ab = list(wb_ab["Character Event"].iter_rows(min_row=2, values_only=True))
    rows_ba = list(wb_ba["Character Event"].iter_rows(min_row=2, values_only=True))
    wb_ab.close()
    wb_ba.close()

    assert rows_ab == rows_ba
    assert [(r[1], r[4], r[9]) for r in rows_ab] == [
        ("Cool Steel", 1, None),
        ("Tighnari", 2, "Lost 50/50"),
        ("Columbina", 1, "Guaranteed"),
    ]


def test_merge_prefers_complete_batch_over_clipped_boundary_ten_pull(tmp_path: Path) -> None:
    meta = _synthetic_metadata()
    hoyo_clipped = tmp_path / "clipped.xlsx"
    hoyo_full = tmp_path / "full.xlsx"
    merged = tmp_path / "merged.xlsx"

    ts = "2026-01-19 04:05:00"
    _write_hoyo_xlsx(
        hoyo_clipped,
        [(i + 1, "700000123", "Character Event Wish", "Cool Steel", ts) for i in range(4)],
    )
    _write_hoyo_xlsx(
        hoyo_full,
        [(i + 1, "700000123", "Character Event Wish", "Cool Steel", ts) for i in range(10)],
    )

    summary = merge_wish_xlsx(hoyo_clipped, hoyo_full, merged, meta)
    assert summary.total_output_pulls == 10
    assert summary.deduplicated_pulls == 4


def test_merge_warns_on_mismatched_uids(tmp_path: Path) -> None:
    meta = _synthetic_metadata()
    h1 = tmp_path / "u1.xlsx"
    h2 = tmp_path / "u2.xlsx"
    out = tmp_path / "out.xlsx"

    _write_hoyo_xlsx(h1, [(1, "700000001", "Character Event Wish", "Cool Steel", "2026-01-19 04:05:00")])
    _write_hoyo_xlsx(h2, [(1, "700000002", "Character Event Wish", "Slingshot", "2026-01-19 04:06:00")])

    summary = merge_wish_xlsx(h1, h2, out, meta)
    assert any("Różne UID" in w for w in summary.warnings)
