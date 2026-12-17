"""Command-line interface for GenToPaimon."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import Sequence

from .constants import BANNER_DISPLAY_NAMES, SERVER_OFFSETS
from .converter import ConversionSummary, convert_hoyo_to_paimon_xlsx, merge_wish_xlsx
from .metadata import fetch_and_save_metadata, load_metadata


def format_summary(summary: ConversionSummary) -> str:
    """Format a ConversionSummary into a short report."""
    lines = []
    if summary.direction == "merge_to_paimon":
        fmt_labels = {"hoyo": "HoYo", "paimon": "Paimon"}
        f1_lbl = fmt_labels.get(summary.file1_format or "", summary.file1_format or "?")
        f2_lbl = fmt_labels.get(summary.file2_format or "", summary.file2_format or "?")
        lines.append("[OK] Merge")
        lines.append(
            f"Plik 1 ({f1_lbl}): {summary.file1_pulls} | "
            f"Plik 2 ({f2_lbl}): {summary.file2_pulls} | "
            f"Duplikaty: {summary.deduplicated_pulls} | "
            f"Wynik: {summary.total_output_pulls}"
        )
        lines.append(f"UID: {summary.uid or '-'} | Serwer: {summary.server}")
    else:
        lines.append("[OK] HoYo -> Paimon")
        lines.append(
            f"UID: {summary.uid or '-'} | Serwer: {summary.server} | Pulle: {summary.total_output_pulls}"
        )

    banner_parts = [
        f"{BANNER_DISPLAY_NAMES.get(cat, cat)}: {count}"
        for cat, count in summary.counts_by_banner.items()
        if count > 0
    ]
    if banner_parts:
        lines.append("Bannery: " + ", ".join(banner_parts))

    if summary.warnings:
        lines.append("Ostrzeżenia: " + " | ".join(summary.warnings))

    lines.append(f"Plik: {summary.output_path}")
    return "\n".join(lines)


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="gentopaimon",
        description="Konwerter HoYoverse (.xlsx) -> Paimon.moe (.xlsx) oraz merge.",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    p_h2p = sub.add_parser("hoyo-to-paimon", help="Konwertuj HoYo .xlsx -> Paimon .xlsx.")
    p_h2p.add_argument("input_xlsx", type=Path, help="Plik .xlsx od HoYoverse.")
    p_h2p.add_argument("-o", "--output", type=Path, default=None, help="Plik wyjściowy .xlsx.")
    p_h2p.add_argument(
        "--server",
        choices=("auto", *sorted(SERVER_OFFSETS)),
        default="auto",
        help="Serwer gry (domyślnie z UID).",
    )

    p_merge = sub.add_parser("merge", help="Scal 2 pliki .xlsx (HoYo/Paimon) -> Paimon .xlsx.")
    p_merge.add_argument("file1_xlsx", type=Path, help="Plik 1 (.xlsx).")
    p_merge.add_argument("file2_xlsx", type=Path, help="Plik 2 (.xlsx).")
    p_merge.add_argument("-o", "--output", type=Path, default=None, help="Plik wyjściowy .xlsx.")
    p_merge.add_argument(
        "--server",
        choices=("auto", *sorted(SERVER_OFFSETS)),
        default="auto",
        help="Serwer gry (domyślnie z UID).",
    )

    p_upd = sub.add_parser("update-metadata", help="Pobierz bazę postaci, broni i bannerów.")
    p_upd.add_argument("--output", type=Path, default=None, help="Docelowy plik metadata.json.")

    return parser


def main(argv: Sequence[str] | None = None) -> int:
    parser = _build_parser()
    args = parser.parse_args(argv)

    try:
        if args.command == "update-metadata":
            meta = fetch_and_save_metadata(target_path=args.output)
            total_banners = sum(len(v) for v in meta.banners.values())
            print(
                f"[OK] Dane zaktualizowane ({meta.updated_at[:10]}): "
                f"{len(meta.characters)} postaci, {len(meta.weapons)} broni, {total_banners} bannerów."
            )
            return 0

        metadata = load_metadata()

        if args.command == "hoyo-to-paimon":
            output = args.output or args.input_xlsx.with_name(
                f"{args.input_xlsx.stem}_paimonmoe.xlsx"
            )
            summary = convert_hoyo_to_paimon_xlsx(
                hoyo_xlsx_path=args.input_xlsx,
                output_paimon_xlsx_path=output,
                metadata=metadata,
                server_override=None if args.server == "auto" else args.server,
            )
            print(format_summary(summary))
            return 0

        if args.command == "merge":
            output = args.output or args.file1_xlsx.with_name(
                f"{args.file1_xlsx.stem}_merged_paimonmoe.xlsx"
            )
            summary = merge_wish_xlsx(
                file1_path=args.file1_xlsx,
                file2_path=args.file2_xlsx,
                output_paimon_xlsx_path=output,
                metadata=metadata,
                server_override=None if args.server == "auto" else args.server,
            )
            print(format_summary(summary))
            return 0
    except Exception as exc:  # noqa: BLE001
        print(f"Błąd: {exc}", file=sys.stderr)
        return 1

    return 0
