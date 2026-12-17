"""Constants and mappings for HoYoverse Excel exports and Paimon.moe Excel format."""

from __future__ import annotations

import re

PAIMON_MOE_DATA_BASE_URL = (
    "https://raw.githubusercontent.com/MadeBaruna/paimon-moe/main/src/data/"
)

BANNER_CATEGORIES: tuple[str, ...] = (
    "character-event",
    "weapon-event",
    "standard",
    "beginners",
    "chronicled",
)

BANNER_DISPLAY_NAMES: dict[str, str] = {
    "character-event": "Character Event",
    "weapon-event": "Weapon Event",
    "standard": "Standard",
    "beginners": "Beginners' Wish",
    "chronicled": "Chronicled Wish",
}

BANNER_CATEGORY_TO_METADATA_SECTION: dict[str, str] = {
    "character-event": "characters",
    "weapon-event": "weapons",
    "standard": "standard",
    "beginners": "beginners",
    "chronicled": "chronicled",
}

RATE_TRACKED_CATEGORIES: set[str] = {"character-event", "weapon-event"}

PAIMON_EXCEL_INFO_HEADER = "Paimon.moe Wish History Export"
PAIMON_EXCEL_VERSION = 4

SERVER_OFFSETS: dict[str, int] = {
    "Asia": 8,
    "China": 8,
    "America": -5,
    "Europe": 1,
}

# Mapping of normalized HoYoverse Excel `Wish type` values to (paimon_category, gacha_code).
WISH_TYPE_TO_BANNER: dict[str, tuple[str, str]] = {
    "character event wish": ("character-event", "301"),
    "character event wish-2": ("character-event", "400"),
    "character event wish - 2": ("character-event", "400"),
    "character event wish 2": ("character-event", "400"),
    "weapon event wish": ("weapon-event", "302"),
    "standard wish": ("standard", "200"),
    "permanent wish": ("standard", "200"),
    "wanderlust invocation": ("standard", "200"),
    "novice wish": ("beginners", "100"),
    "beginners' wish": ("beginners", "100"),
    "beginner's wish": ("beginners", "100"),
    "beginners wish": ("beginners", "100"),
    "chronicled wish": ("chronicled", "500"),
}

CODE_TO_HOYO_WISH_TYPE: dict[str, str] = {
    "301": "Character Event Wish",
    "400": "Character Event Wish-2",
    "302": "Weapon Event Wish",
    "200": "Standard Wish",
    "100": "Novice Wish",
    "500": "Chronicled Wish",
}

DEFAULT_CATEGORY_CODE: dict[str, str] = {
    "character-event": "301",
    "weapon-event": "302",
    "standard": "200",
    "beginners": "100",
    "chronicled": "500",
}

_ZERO_WIDTH_RE = re.compile(r"[\ufeff\u200b\u200c\u200d]")
_DASHES_RE = re.compile(r"[–—−]")
_SPACE_RE = re.compile(r"\s+")
_APOSTROPHE_LOOKALIKES_RE = re.compile(r"[’‘ʼ′´`]")
_DOUBLE_APOSTROPHE_RE = re.compile(r"'{2,}")


def clean_text(value: str) -> str:
    """Strip zero-width characters, normalize whitespace, quotes, SQL '' escapes, and dashes."""
    text = _ZERO_WIDTH_RE.sub("", value).replace("\xa0", " ")
    text = _APOSTROPHE_LOOKALIKES_RE.sub("'", text)
    text = text.replace("“", '"').replace("”", '"')
    text = _DOUBLE_APOSTROPHE_RE.sub("'", text)
    text = _DASHES_RE.sub("-", text)
    return _SPACE_RE.sub(" ", text).strip()


def normalize_wish_type(raw_type: str) -> tuple[str, str] | None:
    """Map a HoYoverse Wish type label to (paimon_category, gacha_code)."""
    normalized = clean_text(raw_type).lower()
    if normalized in WISH_TYPE_TO_BANNER:
        return WISH_TYPE_TO_BANNER[normalized]
    collapsed_hyphen = re.sub(r"\s*-\s*", "-", normalized)
    return WISH_TYPE_TO_BANNER.get(collapsed_hyphen)


def detect_server_from_uid(uid: str | None) -> str:
    """Detect Genshin Impact server region from account UID (fallback: Europe)."""
    digits = "".join(ch for ch in str(uid or "").strip() if ch.isdigit())
    if not digits:
        return "Europe"
    if digits.startswith("6"):
        return "America"
    if digits.startswith("7"):
        return "Europe"
    if digits.startswith("1"):
        if len(digits) == 10 and digits.startswith("18"):
            return "Asia"
        return "China"
    if digits[0] in ("2", "5"):
        return "China"
    if digits[0] in ("8", "9"):
        return "Asia"
    return "Europe"
