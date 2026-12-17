"""Dependency-free JavaScript literal parser for MadeBaruna/paimon-moe data files."""

from __future__ import annotations

import re
from typing import Any

_ITEM_BLOCK_SPLIT_RE = re.compile(r"\n  (?=(?:['\"]?[a-z0-9_-]+['\"]?):\s*\{)")
_ITEM_KEY_RE = re.compile(r"^(['\"]?)([a-z0-9_-]+)\1:\s*\{")
_TOP_NAME_RE = re.compile(r"^\s{4}name:\s*(['\"])((?:\\.|(?!\1).)*)\1", re.M)
_ANY_NAME_RE = re.compile(r"\bname:\s*(['\"])((?:\\.|(?!\1).)*)\1")
_TOP_RARITY_RE = re.compile(r"^\s{4}rarity:\s*(\d+)", re.M)
_ANY_RARITY_RE = re.compile(r"\brarity:\s*(\d+)")
_IDENT_RE = re.compile(r"[A-Za-z0-9_$-]+")
_NUMBER_RE = re.compile(r"-?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?")


class _JSLiteralParser:
    """Recursive-descent parser for JS object/array literals (with comments & trailing commas)."""

    def __init__(self, text: str, pos: int = 0) -> None:
        self.text = text
        self.length = len(text)
        self.pos = pos

    def _skip_ws_and_comments(self) -> None:
        while self.pos < self.length:
            ch = self.text[self.pos]
            if ch in " \t\r\n":
                self.pos += 1
            elif self.text.startswith("//", self.pos):
                nl = self.text.find("\n", self.pos)
                self.pos = self.length if nl == -1 else nl + 1
            elif self.text.startswith("/*", self.pos):
                end = self.text.find("*/", self.pos + 2)
                self.pos = self.length if end == -1 else end + 2
            else:
                break

    def parse_value(self) -> Any:
        self._skip_ws_and_comments()
        if self.pos >= self.length:
            raise ValueError("Unexpected end of JavaScript literal")
        ch = self.text[self.pos]
        if ch == "{":
            return self._parse_object()
        if ch == "[":
            return self._parse_array()
        if ch in ("'", '"'):
            return self._parse_string()
        if ch == "-" or ch.isdigit():
            return self._parse_number()
        for keyword, val in (("true", True), ("false", False), ("null", None), ("undefined", None)):
            if self.text.startswith(keyword, self.pos):
                end_pos = self.pos + len(keyword)
                if end_pos == self.length or not (
                    self.text[end_pos].isalnum() or self.text[end_pos] == "_"
                ):
                    self.pos = end_pos
                    return val
        snippet = self.text[self.pos : self.pos + 40]
        raise ValueError(f"Unexpected token at position {self.pos}: {snippet!r}")

    def _parse_string(self) -> str:
        quote = self.text[self.pos]
        self.pos += 1
        out: list[str] = []
        while self.pos < self.length:
            ch = self.text[self.pos]
            self.pos += 1
            if ch == "\\":
                if self.pos >= self.length:
                    raise ValueError("Unterminated escape in JavaScript string")
                esc = self.text[self.pos]
                self.pos += 1
                if esc == "u" and self.pos + 4 <= self.length:
                    hex_digits = self.text[self.pos : self.pos + 4]
                    out.append(chr(int(hex_digits, 16)))
                    self.pos += 4
                else:
                    out.append({"n": "\n", "r": "\r", "t": "\t"}.get(esc, esc))
            elif ch == quote:
                return "".join(out)
            else:
                out.append(ch)
        raise ValueError("Unterminated JavaScript string literal")

    def _parse_number(self) -> int | float:
        match = _NUMBER_RE.match(self.text, self.pos)
        if not match:
            raise ValueError(f"Invalid number at position {self.pos}")
        raw = match.group(0)
        self.pos = match.end()
        if "." in raw or "e" in raw or "E" in raw:
            return float(raw)
        return int(raw)

    def _parse_array(self) -> list[Any]:
        self.pos += 1  # consume '['
        items: list[Any] = []
        while True:
            self._skip_ws_and_comments()
            if self.pos >= self.length:
                raise ValueError("Unterminated JavaScript array")
            if self.text[self.pos] == "]":
                self.pos += 1
                return items
            items.append(self.parse_value())
            self._skip_ws_and_comments()
            if self.pos < self.length and self.text[self.pos] == ",":
                self.pos += 1

    def _parse_object(self) -> dict[str, Any]:
        self.pos += 1  # consume '{'
        obj: dict[str, Any] = {}
        while True:
            self._skip_ws_and_comments()
            if self.pos >= self.length:
                raise ValueError("Unterminated JavaScript object")
            if self.text[self.pos] == "}":
                self.pos += 1
                return obj
            if self.text[self.pos] in ("'", '"'):
                key = self._parse_string()
            else:
                match = _IDENT_RE.match(self.text, self.pos)
                if not match:
                    raise ValueError(f"Expected object key at position {self.pos}")
                key = match.group(0)
                self.pos = match.end()
            self._skip_ws_and_comments()
            if self.pos >= self.length or self.text[self.pos] != ":":
                raise ValueError(f"Expected ':' after key {key!r} at position {self.pos}")
            self.pos += 1
            obj[key] = self.parse_value()
            self._skip_ws_and_comments()
            if self.pos < self.length and self.text[self.pos] == ",":
                self.pos += 1


def _unescape_js_string(raw: str) -> str:
    return (
        raw.replace("\\'", "'")
        .replace('\\"', '"')
        .replace("\\n", "\n")
        .replace("\\r", "\r")
        .replace("\\t", "\t")
        .replace("\\\\", "\\")
    )


def parse_js_object_literal(text: str, start_pos: int = 0) -> dict[str, Any]:
    """Parse a JavaScript object literal starting at or after ``start_pos``."""
    brace_pos = text.find("{", start_pos)
    if brace_pos == -1:
        raise ValueError("No object literal '{' found in JavaScript source")
    result = _JSLiteralParser(text, brace_pos).parse_value()
    if not isinstance(result, dict):
        raise ValueError("Parsed top-level JavaScript literal is not an object")
    return result


def parse_paimon_items_js(text: str, item_type: str) -> dict[str, dict[str, Any]]:
    """Extract {id: {id, name, rarity, type}} from paimon-moe characters.js or weaponList.js."""
    normalized = text.replace("\r\n", "\n")
    blocks = _ITEM_BLOCK_SPLIT_RE.split(normalized)[1:]
    items: dict[str, dict[str, Any]] = {}
    for block in blocks:
        key_match = _ITEM_KEY_RE.match(block)
        if not key_match:
            continue
        item_id = key_match.group(2)
        name_match = _TOP_NAME_RE.search(block) or _ANY_NAME_RE.search(block)
        rarity_match = _TOP_RARITY_RE.search(block) or _ANY_RARITY_RE.search(block)
        if not name_match or not rarity_match:
            raise ValueError(f"Failed to extract name/rarity for item {item_id!r}")
        items[item_id] = {
            "id": item_id,
            "name": _unescape_js_string(name_match.group(2)),
            "rarity": int(rarity_match.group(1)),
            "type": item_type,
        }
    if not items:
        raise ValueError(f"No {item_type} entries parsed from JS source")
    return items


def parse_paimon_banners_js(text: str) -> dict[str, list[dict[str, Any]]]:
    """Extract banner definitions by section from paimon-moe banners.js."""
    marker = re.search(r"\bexport\s+const\s+banners\s*=", text)
    start_pos = marker.end() if marker else 0
    raw_banners = parse_js_object_literal(text, start_pos=start_pos)

    sections = ("beginners", "standard", "characters", "weapons", "chronicled")
    cleaned: dict[str, list[dict[str, Any]]] = {}
    for section in sections:
        raw_list = raw_banners.get(section, [])
        entries: list[dict[str, Any]] = []
        for entry in raw_list:
            entries.append(
                {
                    "name": entry.get("name", ""),
                    "image": int(entry.get("image", 1)),
                    "start": entry["start"],
                    "end": entry["end"],
                    "timezoneDependent": bool(entry.get("timezoneDependent", False)),
                    "timezoneDependentEnd": bool(entry.get("timezoneDependentEnd", False)),
                    "featured": list(entry.get("featured", [])),
                    "featuredRare": list(entry.get("featuredRare", [])),
                    "version": entry.get("version"),
                }
            )
        cleaned[section] = entries
    return cleaned


def parse_paimon_banners_dual_js(text: str) -> dict[str, str]:
    """Extract {fullName: wish2BannerName} mapping from paimon-moe bannersDual.js."""
    marker = re.search(r"\bexport\s+const\s+bannersDual\s*=", text)
    start_pos = marker.end() if marker else 0
    raw_dual = parse_js_object_literal(text, start_pos=start_pos)

    mapping: dict[str, str] = {}
    for full_name, entries in raw_dual.items():
        if isinstance(entries, list) and len(entries) >= 2 and isinstance(entries[1], dict):
            wish2_name = entries[1].get("name")
            if wish2_name:
                mapping[str(full_name)] = str(wish2_name)
    return mapping
