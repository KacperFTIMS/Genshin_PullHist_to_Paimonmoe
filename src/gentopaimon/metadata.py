"""Offline & updatable game metadata (characters, weapons, banners) from Paimon.moe."""

from __future__ import annotations

import json
import os
import sys
import urllib.request
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any

from .constants import PAIMON_MOE_DATA_BASE_URL, SERVER_OFFSETS, clean_text
from .js_parser import (
    parse_paimon_banners_dual_js,
    parse_paimon_banners_js,
    parse_paimon_items_js,
)


def _resolve_bundled_metadata_path() -> Path:
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS) / "gentopaimon" / "data" / "metadata.json"  # type: ignore[attr-defined]
    return Path(__file__).resolve().parent / "data" / "metadata.json"


BUNDLED_METADATA_PATH = _resolve_bundled_metadata_path()


def get_user_cache_path() -> Path:
    """Return the user-writable cache path for updated metadata."""
    base = Path(os.environ.get("LOCALAPPDATA") or Path.home())
    return base / "GenToPaimon" / "metadata.json"


def normalize_item_name(name: str) -> str:
    """Normalize display item names for resilient case-insensitive matching."""
    return clean_text(name).lower()


@dataclass(frozen=True)
class ItemInfo:
    id: str
    name: str
    rarity: int
    type: str  # "character" | "weapon"


@dataclass(frozen=True)
class BannerInfo:
    name: str
    start: str
    end: str
    image: int = 1
    timezone_dependent: bool = False
    timezone_dependent_end: bool = False
    featured: tuple[str, ...] = ()
    featured_rare: tuple[str, ...] = ()
    version: str | None = None

    @property
    def full_name(self) -> str:
        return f"{self.name} {self.image}"


@dataclass(frozen=True)
class ShiftedBanner:
    name: str
    image: int
    full_name: str
    dual_name: str | None
    start_dt: datetime
    end_dt: datetime
    featured: frozenset[str]
    featured_rare: frozenset[str]


@dataclass
class GameMetadata:
    updated_at: str
    source: str
    characters: dict[str, ItemInfo]
    weapons: dict[str, ItemInfo]
    banners: dict[str, list[BannerInfo]]
    banners_dual: dict[str, str] = field(default_factory=dict)
    _by_exact_name: dict[str, ItemInfo] = field(init=False, repr=False)
    _by_norm_name: dict[str, ItemInfo] = field(init=False, repr=False)

    def __post_init__(self) -> None:
        self._by_exact_name = {}
        self._by_norm_name = {}
        for item in (*self.characters.values(), *self.weapons.values()):
            self._by_exact_name[item.name] = item
            self._by_norm_name[normalize_item_name(item.name)] = item

    def lookup_by_name(self, name: str) -> ItemInfo | None:
        """Look up a character or weapon by its English display name."""
        stripped = name.strip()
        if stripped in self._by_exact_name:
            return self._by_exact_name[stripped]
        return self._by_norm_name.get(normalize_item_name(stripped))

    def lookup_by_id(self, item_id: str, item_type: str | None = None) -> ItemInfo | None:
        """Look up an item by its Paimon.moe slug id."""
        if item_type == "character":
            return self.characters.get(item_id)
        if item_type == "weapon":
            return self.weapons.get(item_id)
        return self.characters.get(item_id) or self.weapons.get(item_id)

    def get_shifted_banners(self, banner_section: str, server: str) -> list[ShiftedBanner]:
        """Return banners adjusted from Asia/UTC+8 to the given server timezone."""
        offset = SERVER_OFFSETS.get(server, SERVER_OFFSETS["Europe"])
        diff = 8 - offset
        shifted: list[ShiftedBanner] = []
        for banner in self.banners.get(banner_section, []):
            start_dt = datetime.strptime(banner.start, "%Y-%m-%d %H:%M:%S")
            end_dt = datetime.strptime(banner.end, "%Y-%m-%d %H:%M:%S")
            if banner.timezone_dependent:
                start_dt -= timedelta(hours=diff)
            if banner.timezone_dependent_end:
                end_dt -= timedelta(hours=diff)
            shifted.append(
                ShiftedBanner(
                    name=banner.name,
                    image=banner.image,
                    full_name=banner.full_name,
                    dual_name=self.banners_dual.get(banner.full_name),
                    start_dt=start_dt,
                    end_dt=end_dt,
                    featured=frozenset(banner.featured),
                    featured_rare=frozenset(banner.featured_rare),
                )
            )
        return shifted

    def get_banner_list_rows(self, server: str) -> list[tuple[str, str, str]]:
        """Build rows for the 'Banner List' sheet matching Paimon.moe export.js."""
        offset = SERVER_OFFSETS.get(server, SERVER_OFFSETS["Europe"])
        diff = timedelta(hours=8 - offset)
        rows: list[tuple[str, str, str]] = []
        for sec in ("beginners", "standard", "characters", "weapons", "chronicled"):
            for banner in self.banners.get(sec, []):
                start_dt = datetime.strptime(banner.start, "%Y-%m-%d %H:%M:%S") - diff
                end_dt = datetime.strptime(banner.end, "%Y-%m-%d %H:%M:%S") - diff
                rows.append(
                    (
                        banner.name,
                        start_dt.strftime("%Y-%m-%d %H:%M:%S"),
                        end_dt.strftime("%Y-%m-%d %H:%M:%S"),
                    )
                )
        return rows

    def to_dict(self) -> dict[str, Any]:
        """Serialize metadata to a compact JSON-ready dictionary."""
        return {
            "updated_at": self.updated_at,
            "source": self.source,
            "characters": {
                k: {"id": v.id, "name": v.name, "rarity": v.rarity, "type": v.type}
                for k, v in self.characters.items()
            },
            "weapons": {
                k: {"id": v.id, "name": v.name, "rarity": v.rarity, "type": v.type}
                for k, v in self.weapons.items()
            },
            "banners": {
                sec: [
                    {
                        "name": b.name,
                        "image": b.image,
                        "start": b.start,
                        "end": b.end,
                        "timezoneDependent": b.timezone_dependent,
                        "timezoneDependentEnd": b.timezone_dependent_end,
                        "featured": list(b.featured),
                        "featuredRare": list(b.featured_rare),
                        "version": b.version,
                    }
                    for b in blist
                ]
                for sec, blist in self.banners.items()
            },
            "bannersDual": self.banners_dual,
        }

    @classmethod
    def from_dict(cls, payload: dict[str, Any], source: str = "file") -> GameMetadata:
        characters = {
            k: ItemInfo(
                id=v["id"],
                name=v["name"],
                rarity=int(v["rarity"]),
                type=v.get("type", "character"),
            )
            for k, v in payload.get("characters", {}).items()
        }
        weapons = {
            k: ItemInfo(
                id=v["id"],
                name=v["name"],
                rarity=int(v["rarity"]),
                type=v.get("type", "weapon"),
            )
            for k, v in payload.get("weapons", {}).items()
        }
        banners: dict[str, list[BannerInfo]] = {}
        for sec, blist in payload.get("banners", {}).items():
            banners[sec] = [
                BannerInfo(
                    name=b.get("name", ""),
                    image=int(b.get("image", 1)),
                    start=b["start"],
                    end=b["end"],
                    timezone_dependent=bool(b.get("timezoneDependent", False)),
                    timezone_dependent_end=bool(b.get("timezoneDependentEnd", False)),
                    featured=tuple(b.get("featured", ())),
                    featured_rare=tuple(b.get("featuredRare", ())),
                    version=b.get("version"),
                )
                for b in blist
            ]
        banners_dual = {str(k): str(v) for k, v in payload.get("bannersDual", {}).items()}
        return cls(
            updated_at=payload.get("updated_at", "1970-01-01T00:00:00Z"),
            source=source,
            characters=characters,
            weapons=weapons,
            banners=banners,
            banners_dual=banners_dual,
        )


def _parse_iso_ts(value: str) -> datetime:
    cleaned = value.strip()
    if cleaned.endswith("Z"):
        cleaned = cleaned[:-1] + "+00:00"
    try:
        dt = datetime.fromisoformat(cleaned)
    except ValueError:
        return datetime(1970, 1, 1, tzinfo=timezone.utc)
    if dt.tzinfo is None:
        return dt.replace(tzinfo=timezone.utc)
    return dt


def _load_metadata_file(path: Path, source_label: str) -> GameMetadata:
    payload = json.loads(path.read_text(encoding="utf-8"))
    return GameMetadata.from_dict(payload, source=source_label)


def load_metadata(custom_path: Path | None = None) -> GameMetadata:
    """Load the freshest available metadata (bundled vs user cache, or custom path)."""
    if custom_path is not None:
        return _load_metadata_file(custom_path, source_label=str(custom_path))

    candidates: list[GameMetadata] = []
    if BUNDLED_METADATA_PATH.is_file():
        candidates.append(_load_metadata_file(BUNDLED_METADATA_PATH, source_label="bundled"))

    cache_path = get_user_cache_path()
    if cache_path.is_file():
        try:
            candidates.append(_load_metadata_file(cache_path, source_label="cache"))
        except (OSError, ValueError, KeyError):
            pass

    if not candidates:
        raise FileNotFoundError("Brak pliku metadata.json. Uruchom aktualizację danych.")

    candidates.sort(key=lambda m: _parse_iso_ts(m.updated_at), reverse=True)
    return candidates[0]


def _download_text(url: str, timeout: int) -> str:
    req = urllib.request.Request(url, headers={"User-Agent": "GenToPaimon/0.1"})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read().decode("utf-8")


def fetch_and_save_metadata(
    target_path: Path | None = None,
    timeout: int = 20,
) -> GameMetadata:
    """Download characters, weapons, banners, and dual banners from MadeBaruna/paimon-moe."""
    characters_js = _download_text(PAIMON_MOE_DATA_BASE_URL + "characters.js", timeout)
    weapons_js = _download_text(PAIMON_MOE_DATA_BASE_URL + "weaponList.js", timeout)
    banners_js = _download_text(PAIMON_MOE_DATA_BASE_URL + "banners.js", timeout)
    banners_dual_js = _download_text(PAIMON_MOE_DATA_BASE_URL + "bannersDual.js", timeout)

    characters_raw = parse_paimon_items_js(characters_js, "character")
    weapons_raw = parse_paimon_items_js(weapons_js, "weapon")
    banners_raw = parse_paimon_banners_js(banners_js)
    banners_dual_raw = parse_paimon_banners_dual_js(banners_dual_js)

    updated_at = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    payload = {
        "updated_at": updated_at,
        "source": PAIMON_MOE_DATA_BASE_URL,
        "characters": characters_raw,
        "weapons": weapons_raw,
        "banners": banners_raw,
        "bannersDual": banners_dual_raw,
    }

    dest = target_path if target_path is not None else get_user_cache_path()
    dest.parent.mkdir(parents=True, exist_ok=True)
    dest.write_text(json.dumps(payload, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")

    label = "bundled" if dest.resolve() == BUNDLED_METADATA_PATH.resolve() else "cache"
    return GameMetadata.from_dict(payload, source=label)
