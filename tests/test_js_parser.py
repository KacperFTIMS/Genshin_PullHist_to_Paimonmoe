"""Unit tests for the dependency-free JavaScript literal parser."""

from __future__ import annotations

import pytest

from gentopaimon.js_parser import (
    parse_js_object_literal,
    parse_paimon_banners_dual_js,
    parse_paimon_banners_js,
    parse_paimon_items_js,
)


def test_parse_js_object_literal_handles_comments_quotes_and_trailing_commas() -> None:
    js = """
    // leading comment
    const sample = {
      unquotedKey: 'hello \\'world\\'',
      "quoted-key": [
        1,
        2.5,
        true,
        false,
        null, // trailing comma in array
      ],
      /* block
         comment */
      nested: { a: "x", b: 42, },
    };
    """
    parsed = parse_js_object_literal(js)
    assert parsed["unquotedKey"] == "hello 'world'"
    assert parsed["quoted-key"] == [1, 2.5, True, False, None]
    assert parsed["nested"] == {"a": "x", "b": 42}


def test_parse_paimon_items_js_extracts_top_level_fields() -> None:
    js = """
import { weapons } from './weapons';
export const weaponList = {
  wolfs_gravestone: {
    name: 'Wolf\\'s Gravestone',
    id: 'wolfs_gravestone',
    rarity: 5,
    ascension: [
      { items: [{ name: 'Fetters', amount: 5 }] }
    ],
  },
  new_bough: {
    name: 'New Bough',
    id: 'new_bough',
    rarity: 4,
  },
};
"""
    items = parse_paimon_items_js(js, "weapon")
    assert set(items.keys()) == {"wolfs_gravestone", "new_bough"}
    assert items["wolfs_gravestone"] == {
        "id": "wolfs_gravestone",
        "name": "Wolf's Gravestone",
        "rarity": 5,
        "type": "weapon",
    }
    assert items["new_bough"]["rarity"] == 4


def test_parse_paimon_banners_js_extracts_all_sections_and_image() -> None:
    js = """
export const banners = {
  beginners: [
    { name: "Beginners' Wish", image: 1, start: '2000-01-01 00:00:00', end: '2200-01-01 00:00:00' },
  ],
  standard: [
    { name: 'Wanderlust Invocation', image: 1, start: '2000-01-01 00:00:00', end: '2200-01-01 00:00:00' },
  ],
  characters: [
    {
      name: 'Test Banner',
      image: 2,
      start: '2026-01-01 11:00:00',
      end: '2026-01-21 17:59:59',
      timezoneDependent: true,
      featured: ['columbina'],
      featuredRare: ['alyosha', 'fischl'],
      version: '6.3',
    },
  ],
  weapons: [],
  chronicled: [],
};
"""
    banners = parse_paimon_banners_js(js)
    assert len(banners["beginners"]) == 1
    assert len(banners["standard"]) == 1
    assert banners["characters"][0]["image"] == 2
    assert banners["characters"][0]["timezoneDependent"] is True
    assert banners["characters"][0]["timezoneDependentEnd"] is False
    assert banners["characters"][0]["featured"] == ["columbina"]
    assert banners["characters"][0]["featuredRare"] == ["alyosha", "fischl"]


def test_parse_paimon_banners_dual_js() -> None:
    js = """
export const bannersDual = {
  'Somnias a Luna 1': [
    { name: 'Somnias a Luna', image: 1, shortName: 'Columbina' },
    { name: 'Astral Actuation', image: 1, shortName: 'Ineffa' },
  ],
  'Secretum Secretorum 2': [
    { name: 'Secretum Secretorum', image: 2 },
    { name: 'Born of Ocean Swell', image: 2 },
  ],
};
"""
    dual = parse_paimon_banners_dual_js(js)
    assert dual == {
        "Somnias a Luna 1": "Astral Actuation",
        "Secretum Secretorum 2": "Born of Ocean Swell",
    }


def test_parse_js_object_literal_raises_on_invalid_input() -> None:
    with pytest.raises(ValueError):
        parse_js_object_literal("const x = 123;")
