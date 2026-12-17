"""Core bidirectional conversion between HoYoverse Wish Log .xlsx and Paimon.moe .xlsx."""

from __future__ import annotations

from collections import Counter
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

from .constants import (
    BANNER_CATEGORIES,
    BANNER_CATEGORY_TO_METADATA_SECTION,
    BANNER_DISPLAY_NAMES,
    RATE_TRACKED_CATEGORIES,
    detect_server_from_uid,
)
from .excel_io import (
    PaimonPullRow,
    RawWishRecord,
    detect_excel_format,
    read_hoyo_xlsx,
    read_paimon_xlsx,
    write_paimon_xlsx,
)
from .metadata import GameMetadata, ItemInfo, ShiftedBanner


@dataclass(frozen=True)
class ResolvedPull:
    type: str  # "character" | "weapon"
    code: str
    id: str
    name: str
    time: str
    dt: datetime
    rarity: int


@dataclass
class ConversionSummary:
    direction: str  # "hoyo_to_paimon" | "merge_to_paimon"
    uid: str
    server: str
    total_input_pulls: int
    total_output_pulls: int
    counts_by_banner: dict[str, int]
    warnings: list[str]
    output_path: Path
    file1_pulls: int = 0
    file2_pulls: int = 0
    deduplicated_pulls: int = 0
    file1_format: str | None = None
    file2_format: str | None = None


def _find_banner_for_pull(
    banners: list[ShiftedBanner],
    cur_idx: int,
    cur_banner: ShiftedBanner | None,
    last_banner: ShiftedBanner | None,
    dt: datetime,
    warnings: list[str],
    warned_fallback: list[bool],
) -> tuple[int, ShiftedBanner | None, ShiftedBanner | None]:
    if not banners:
        return cur_idx, None, None

    if cur_banner is None or cur_banner.end_dt < dt:
        found_idx: int | None = None
        for idx in range(cur_idx + 1, len(banners)):
            if banners[idx].start_dt <= dt < banners[idx].end_dt:
                found_idx = idx
                break
        if found_idx is not None:
            selected = banners[found_idx]
            return found_idx, selected, selected

        # Maintenance gap between banners: match Paimon.moe by keeping the previous banner.
        if last_banner is not None:
            return cur_idx, last_banner, last_banner

        fallback_idx = 0
        for idx, banner in enumerate(banners):
            if banner.start_dt <= dt:
                fallback_idx = idx
        fallback = banners[fallback_idx]
        if not warned_fallback[0]:
            warnings.append(
                f"Brak okna bannera dla {dt:%Y-%m-%d %H:%M:%S}, użyto: {fallback.name}."
            )
            warned_fallback[0] = True
        return fallback_idx, fallback, fallback

    return cur_idx, cur_banner, last_banner


def build_paimon_sheet_rows(
    pulls: list[ResolvedPull],
    category: str,
    metadata: GameMetadata,
    server: str,
    warnings: list[str],
) -> list[PaimonPullRow]:
    """Compute pity, #Roll, Group, banner name, Part, and 50/50 status for a Paimon.moe sheet."""
    section = BANNER_CATEGORY_TO_METADATA_SECTION[category]
    banners = metadata.get_shifted_banners(section, server)
    with_rate = category in RATE_TRACKED_CATEGORIES

    cur_idx = -1
    cur_banner: ShiftedBanner | None = None
    last_banner: ShiftedBanner | None = None
    warned_fallback = [False]

    legendary = 0
    rare = 0
    rate_up_5 = False
    rate_up_4 = False

    last_banner_full_name = ""
    last_time = ""
    roll_num = 0
    group_num = 0
    striped = False

    rows: list[PaimonPullRow] = []
    for pull in pulls:
        rare += 1
        legendary += 1

        cur_idx, cur_banner, last_banner = _find_banner_for_pull(
            banners, cur_idx, cur_banner, last_banner, pull.dt, warnings, warned_fallback
        )

        banner_full_name = cur_banner.full_name if cur_banner is not None else ""
        if banner_full_name != last_banner_full_name:
            roll_num = 0
            group_num = 0
            last_time = ""
        roll_num += 1

        if pull.time != last_time:
            group_num += 1
            striped = not striped

        last_banner_full_name = banner_full_name
        last_time = pull.time

        if pull.rarity == 5:
            pity = legendary
            legendary = 0
        elif pull.rarity == 4:
            pity = rare
            rare = 0
        else:
            pity = 1

        guaranteed_label = ""
        if with_rate and cur_banner is not None and pull.rarity > 3:
            if pull.rarity == 5:
                was_guaranteed = rate_up_5
                won_featured = pull.id in cur_banner.featured
                rate_up_5 = not won_featured
            else:
                was_guaranteed = rate_up_4
                won_featured = pull.id in cur_banner.featured_rare
                rate_up_4 = not won_featured

            if was_guaranteed:
                guaranteed_label = "Guaranteed"
            elif won_featured:
                guaranteed_label = "Won 50/50"
            else:
                guaranteed_label = "Lost 50/50"

        if cur_banner is not None:
            if pull.code == "400":
                banner_name = cur_banner.dual_name or cur_banner.name
            else:
                banner_name = cur_banner.name
        else:
            banner_name = ""

        part = "Wish 2" if pull.code == "400" else ""

        rows.append(
            PaimonPullRow(
                item_type="Character" if pull.type == "character" else "Weapon",
                name=pull.name,
                time_str=pull.time,
                rarity=pull.rarity,
                pity=pity,
                roll_num=roll_num,
                group_num=group_num,
                banner_name=banner_name,
                part=part,
                guaranteed=guaranteed_label,
                striped=striped,
            )
        )

    return rows


def _raise_if_unknown_items(unknown_items: set[str]) -> None:
    if unknown_items:
        listed = ", ".join(sorted(unknown_items))
        raise ValueError(f"Nieznane przedmioty: {listed}. Kliknij 'Aktualizuj'.")


def _resolve_excel_records(
    records: list[RawWishRecord],
    metadata: GameMetadata,
) -> dict[str, list[ResolvedPull]]:
    unknown_items: set[str] = set()
    by_category: dict[str, list[ResolvedPull]] = {cat: [] for cat in BANNER_CATEGORIES}

    for rec in records:
        item: ItemInfo | None = metadata.lookup_by_name(rec.item_name)
        if item is None:
            unknown_items.add(rec.item_name)
            continue
        by_category[rec.category].append(
            ResolvedPull(
                type=item.type,
                code=rec.code,
                id=item.id,
                name=item.name,
                time=rec.time_str,
                dt=rec.dt,
                rarity=item.rarity,
            )
        )

    _raise_if_unknown_items(unknown_items)
    return by_category


def _load_any_excel_resolved(
    path: Path,
    metadata: GameMetadata,
) -> tuple[dict[str, list[ResolvedPull]], str, str, int, list[str]]:
    fmt = detect_excel_format(path)
    if fmt == "hoyo":
        records, warnings = read_hoyo_xlsx(path)
        by_cat = _resolve_excel_records(records, metadata)
        uids = [r.uid for r in records if r.uid]
        uid = uids[0] if uids else ""
        if len(set(uids)) > 1:
            warnings.append(
                f"Wiele UID w pliku '{Path(path).name}': {', '.join(sorted(set(uids)))}."
            )
        return by_cat, "hoyo", uid, len(records), warnings

    imported, warnings = read_paimon_xlsx(path)
    unknown_items: set[str] = set()
    by_cat: dict[str, list[ResolvedPull]] = {cat: [] for cat in BANNER_CATEGORIES}
    for pull in imported:
        item: ItemInfo | None = metadata.lookup_by_name(pull.item_name)
        if item is None:
            unknown_items.add(pull.item_name)
            continue
        by_cat[pull.category].append(
            ResolvedPull(
                type=item.type,
                code=pull.code,
                id=item.id,
                name=item.name,
                time=pull.time_str,
                dt=pull.dt,
                rarity=item.rarity,
            )
        )
    _raise_if_unknown_items(unknown_items)
    return by_cat, "paimon", "", len(imported), warnings


def _group_by_timestamp(pulls: list[ResolvedPull]) -> dict[str, list[ResolvedPull]]:
    batches: dict[str, list[ResolvedPull]] = {}
    for pull in pulls:
        batches.setdefault(pull.time, []).append(pull)
    return batches


def _merge_category_pulls(
    pulls_a: list[ResolvedPull],
    pulls_b: list[ResolvedPull],
    category: str,
    warnings: list[str],
) -> list[ResolvedPull]:
    batches_a = _group_by_timestamp(pulls_a)
    batches_b = _group_by_timestamp(pulls_b)
    merged: list[ResolvedPull] = []

    for timestamp in sorted(set(batches_a) | set(batches_b)):
        batch_a = batches_a.get(timestamp)
        batch_b = batches_b.get(timestamp)
        if batch_a is None:
            merged.extend(batch_b)  # type: ignore[arg-type]
        elif batch_b is None:
            merged.extend(batch_a)
        elif len(batch_a) > len(batch_b):
            merged.extend(batch_a)
        elif len(batch_b) > len(batch_a):
            merged.extend(batch_b)
        else:
            if Counter((p.id, p.code) for p in batch_a) != Counter(
                (p.id, p.code) for p in batch_b
            ):
                banner_label = BANNER_DISPLAY_NAMES.get(category, category)
                warnings.append(
                    f"Różne pulle dla {banner_label} ({timestamp}), użyto pliku 2."
                )
            merged.extend(batch_b)

    return merged


def _write_resolved_to_paimon_xlsx(
    resolved_by_cat: dict[str, list[ResolvedPull]],
    output_paimon_xlsx_path: Path,
    metadata: GameMetadata,
    server: str,
    warnings: list[str],
) -> tuple[dict[str, int], int, Path]:
    sheets_data: dict[str, list[PaimonPullRow]] = {}
    counts_by_banner: dict[str, int] = {}
    total_output_pulls = 0

    for category in BANNER_CATEGORIES:
        pulls = resolved_by_cat[category]
        counts_by_banner[category] = len(pulls)
        total_output_pulls += len(pulls)
        sheets_data[category] = build_paimon_sheet_rows(
            pulls, category, metadata, server, warnings
        )

    if counts_by_banner.get("chronicled", 0) > 0:
        warnings.append(
            "Chronicled Wish zapisany w pliku, ale Paimon.moe Import Excel go pomija."
        )

    banner_list_rows = metadata.get_banner_list_rows(server)
    output_path = Path(output_paimon_xlsx_path)
    write_paimon_xlsx(sheets_data, banner_list_rows, output_path)
    return counts_by_banner, total_output_pulls, output_path


def convert_hoyo_to_paimon_xlsx(
    hoyo_xlsx_path: Path,
    output_paimon_xlsx_path: Path,
    metadata: GameMetadata,
    server_override: str | None = None,
) -> ConversionSummary:
    """Convert HoYoverse Wish Log .xlsx into a full Paimon.moe-importable .xlsx workbook."""
    records, warnings = read_hoyo_xlsx(hoyo_xlsx_path)
    resolved_by_cat = _resolve_excel_records(records, metadata)

    uids = [r.uid for r in records if r.uid]
    uid = uids[0] if uids else ""
    if len(set(uids)) > 1:
        warnings.append(f"Wiele UID w pliku: {', '.join(sorted(set(uids)))}.")

    if server_override and server_override != "auto":
        server = server_override
    else:
        server = detect_server_from_uid(uid)

    counts_by_banner, total_output_pulls, output_path = _write_resolved_to_paimon_xlsx(
        resolved_by_cat, output_paimon_xlsx_path, metadata, server, warnings
    )

    return ConversionSummary(
        direction="hoyo_to_paimon",
        uid=uid,
        server=server,
        total_input_pulls=len(records),
        total_output_pulls=total_output_pulls,
        counts_by_banner=counts_by_banner,
        warnings=warnings,
        output_path=output_path,
    )


def merge_wish_xlsx(
    file1_path: Path,
    file2_path: Path,
    output_paimon_xlsx_path: Path,
    metadata: GameMetadata,
    server_override: str | None = None,
) -> ConversionSummary:
    """Merge any two HoYoverse/Paimon.moe .xlsx files into a deduplicated Paimon.moe .xlsx."""
    by_cat1, fmt1, uid1, count1, warn1 = _load_any_excel_resolved(file1_path, metadata)
    by_cat2, fmt2, uid2, count2, warn2 = _load_any_excel_resolved(file2_path, metadata)
    warnings = [*warn1, *warn2]

    if uid1 and uid2 and uid1 != uid2:
        warnings.append(f"Różne UID w plikach: {uid1}, {uid2}.")

    uid = uid1 or uid2
    if server_override and server_override != "auto":
        server = server_override
    else:
        server = detect_server_from_uid(uid)
        if not uid:
            warnings.append("Brak UID, użyto domyślnego serwera: Europe.")

    merged_by_cat: dict[str, list[ResolvedPull]] = {}
    for category in BANNER_CATEGORIES:
        merged_by_cat[category] = _merge_category_pulls(
            by_cat1[category], by_cat2[category], category, warnings
        )

    counts_by_banner, total_output_pulls, output_path = _write_resolved_to_paimon_xlsx(
        merged_by_cat, output_paimon_xlsx_path, metadata, server, warnings
    )
    deduplicated_pulls = max(0, (count1 + count2) - total_output_pulls)

    return ConversionSummary(
        direction="merge_to_paimon",
        uid=uid,
        server=server,
        total_input_pulls=count1 + count2,
        total_output_pulls=total_output_pulls,
        counts_by_banner=counts_by_banner,
        warnings=warnings,
        output_path=output_path,
        file1_pulls=count1,
        file2_pulls=count2,
        deduplicated_pulls=deduplicated_pulls,
        file1_format=fmt1,
        file2_format=fmt2,
    )
