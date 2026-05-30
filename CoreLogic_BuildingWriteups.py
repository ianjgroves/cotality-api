from __future__ import annotations

import os
import sys
from collections import defaultdict
from datetime import datetime
from typing import Any, Dict, Iterable, List, Optional

try:
    from docx import Document
except ImportError:
    Document = None

from CoreLogic_TemplateBuilder import (
    build_id_index,
    extract_parents,
    flatten_occupancy_groups,
    get_material_groups,
    get_occupancy_groups,
    get_security_token,
    get_valuation_by_policy_number,
    iter_groups_recursive,
)


ISO_CONSTRUCTION_MAP = {
    1: "Frame (ISO 1)",
    2: "Joisted Masonry (ISO 2)",
    3: "Non-Combustible (ISO 3)",
    4: "Steel Frame (ISO 4)",
    5: "Protected Steel Frame (ISO 5)",
    6: "Reinforced Concrete Frame (ISO 6)",
}

NUMBER_WORDS = {
    0: "zero",
    1: "one",
    2: "two",
    3: "three",
    4: "four",
    5: "five",
    6: "six",
    7: "seven",
    8: "eight",
    9: "nine",
    10: "ten",
}

MATERIAL_PHRASE_OVERRIDES = {
    "acoustical, suspended": "suspended acoustical tile",
    "block, concrete": "concrete block",
    "block, glass": "glass block",
    "boiler and piping only": "boiler and piping",
    "brick on frame": "brick veneer",
    "brick on masonry": "brick",
    "carpet, broadloom": "broadloom carpet",
    "chilled water, with air handling units": "chilled-water air-handling systems",
    "chilled water, with fan coil units": "chilled-water fan coil units",
    "ceiling, drywall": "drywall ceiling",
    "concrete, poured": "poured concrete",
    "concrete, poured-in-place": "poured-in-place concrete",
    'concrete poured-in-place 7" to 10"': "poured-in-place concrete",
    "concrete, precast panels": "precast concrete panels",
    "concrete, tilt-up panels": "tilt-up concrete panels",
    "concrete block, split face": "split-face concrete block",
    "drywall, painted": "painted drywall",
    "electric baseboard or wall unit": "electric baseboard or wall units",
    "forced cool air": "forced-air systems",
    "forced warm air": "forced warm-air systems",
    "gas oil or electric suspended unit heater": "suspended unit heaters",
    "glass wall": "glass",
    "metal, sheet": "sheet metal",
    "metal, or other on frame siding": "metal siding on frame",
    "metal, or other on girts siding": "metal siding on girts",
    "metal, or other on masonry siding": "metal siding on masonry",
    "metal or other on frame siding": "metal siding on frame",
    "metal or other on girts siding": "metal siding on girts",
    "metal or other on masonry siding": "metal siding on masonry",
    "panels, translucent": "translucent panels",
    "rooftop unit": "rooftop HVAC units",
    "shakes, wood": "wood shakes",
    "siding, metal": "metal siding",
    "siding, vinyl": "vinyl siding",
    "single ply membrane": "single-ply membrane",
    "shingles, fiberglass": "fiberglass shingles",
    "steam/hot water with radiators": "steam/hot-water radiator systems",
    "steam/hot water with unit heaters": "steam/hot-water unit heaters",
    "studs girts etc..": "studs and girts",
    "stucco on masonry": "stucco",
    "stucco on frame": "stucco",
    "tile, acoustical": "acoustical tile",
    "tile, clay": "clay tile",
    "tile, concrete": "concrete tile",
    "tile, ceramic": "ceramic tile",
    "tile, metal": "metal tile",
    "tile, quarry": "quarry tile",
    "tile, rubber": "rubber tile",
    "tile, vinyl composite": "vinyl composite tile",
    "thru-wall units": "thru-wall HVAC units",
    "translucent panels fiberglass": "fiberglass translucent panels",
    "unit air conditioners, air cooled": "air-cooled unit air conditioners",
    "unit air conditioners, water cooled": "water-cooled unit air conditioners",
    "ventilation only": "ventilation",
    "wood on frame siding": "wood siding",
    "none": "",
    "n/a": "",
}

OCCUPANCY_PHRASE_OVERRIDES = {
    "dressing and shower facility": "dressing and shower",
    "manufacturing, heavy": "heavy manufacturing",
    "manufacturing, light": "light manufacturing",
    "mechanical penthouse": "mechanical penthouse",
    "office, low-rise": "low-rise office",
    "utility building": "utility building",
    "warehouse, heavy": "heavy warehouse",
    "warehouse, light": "light warehouse",
}

GENERIC_WALL_PHRASES = {
    "studs and girts",
}

THE_PREFIX_BUILDING_TYPES = {
    "building",
    "center",
    "house",
    "office",
    "plant",
    "shed",
    "shop",
    "store",
    "warehouse",
    "workshop",
}

EXTERIOR_WALL_FINISH_HINTS = (
    " on frame",
    " on masonry",
    " on girts",
    "siding",
    "curtain wall",
    "eifs",
    "stucco",
    "stone",
    "precast",
    "tilt-up",
    "poured-in-place",
    "sandwich panels",
    "half log",
)

MATERIAL_CATEGORY_BY_GROUP_ID = {
    13: "ceilings",
    14: "cooling",
    15: "electrical",
    16: "exterior_walls",
    17: "floors",
    18: "heating",
    19: "interior_walls",
    20: "interior_wall_structure",
    21: "roof_finish",
    22: "roof_pitch",
    44: "fire_protection",
    45: "plumbing",
    46: "elevators",
    47: "wall_openings",
    49: "total_length",
}

NARRATIVE_MATERIAL_CATEGORIES = {
    "ceilings",
    "cooling",
    "exterior_walls",
    "floors",
    "heating",
    "interior_walls",
    "roof_finish",
    "roof_pitch",
}

LEADING_MATERIAL_ADJECTIVES = {
    "acoustical",
    "built-up",
    "ceramic",
    "cold",
    "composite",
    "concrete",
    "drywall",
    "fiberglass",
    "glass",
    "gypsum",
    "lightweight",
    "metal",
    "painted",
    "poured",
    "precast",
    "reinforced",
    "sealed",
    "sheet",
    "single-ply",
    "split-face",
    "steel",
    "suspended",
    "tilt-up",
    "translucent",
    "unfinished",
    "vinyl",
    "wood",
}


def _to_int(value: Any, default: int = 0) -> int:
    try:
        if value in (None, ""):
            return default
        return int(float(value))
    except Exception:
        return default


def _to_float(value: Any, default: float = 0.0) -> float:
    try:
        if value in (None, ""):
            return default
        return float(value)
    except Exception:
        return default


def _clean_text(value: Any) -> str:
    return str(value or "").strip()


def oxford_join(items: Iterable[str], conjunction: str = "and") -> str:
    vals = [str(x).strip() for x in items if str(x).strip()]
    if not vals:
        return ""
    if len(vals) == 1:
        return vals[0]
    if len(vals) == 2:
        return f"{vals[0]} {conjunction} {vals[1]}"
    return f"{', '.join(vals[:-1])}, {conjunction} {vals[-1]}"


def format_area(value: float) -> str:
    return f"{value:,.0f}"


def format_height(value: float) -> str:
    rounded = round(value, 1)
    if abs(rounded - int(rounded)) < 0.05:
        return f"{int(round(rounded))}'"
    return f"{rounded:.1f}'"


def number_word(value: int) -> str:
    return NUMBER_WORDS.get(value, str(value))


def building_display_name(building: Dict[str, Any]) -> str:
    name = _clean_text(building.get("Name"))
    number = _clean_text(building.get("Number"))
    if name:
        lower_name = name.lower()
        rule_name = name
        for sep in (" - ", " – ", " — "):
            if sep in name:
                rule_name = name.split(sep, 1)[0].strip()
                break
        parts = [part for part in rule_name.split() if part]
        first = parts[0].lower() if parts else ""
        last = parts[-1].lower() if parts else ""
        if (
            not lower_name.startswith("the ")
            and len(parts) >= 2
            and last in THE_PREFIX_BUILDING_TYPES
            and first not in {"tower", "building"}
        ):
            return f"The {name}"
        return name
    if number:
        return f"Building {int(number):d}" if number.isdigit() else f"Building {number}"
    return "This building"


def build_material_lookup(material_groups: Dict[str, Any]) -> tuple[Dict[int, str], Dict[tuple[int, int], str]]:
    parents_top = extract_parents(material_groups)
    id_index = build_id_index(parents_top)
    all_groups = list(iter_groups_recursive(parents_top, id_index)) or parents_top

    group_desc_by_id: Dict[int, str] = {}
    item_desc_by_key: Dict[tuple[int, int], str] = {}

    for group in all_groups:
        if not isinstance(group, dict):
            continue
        group_id = _to_int(group.get("Id"), default=0)
        if group_id <= 0:
            continue
        group_desc = _clean_text(group.get("Description"))
        group_desc_by_id[group_id] = group_desc

        materials = group.get("Materials") or []
        if not isinstance(materials, list):
            continue
        for mat in materials:
            if not isinstance(mat, dict):
                continue
            mat_group_id = _to_int(mat.get("GroupId"), default=group_id)
            item_id = _to_int(mat.get("Id"), default=0)
            if mat_group_id <= 0 or item_id <= 0:
                continue
            item_desc = _clean_text(
                mat.get("ReportDescription")
                or mat.get("Description")
                or mat.get("Desription")
            )
            if item_desc:
                item_desc_by_key[(mat_group_id, item_id)] = item_desc

    return group_desc_by_id, item_desc_by_key


def build_occupancy_lookup(occs: Dict[str, Any]) -> Dict[int, str]:
    _, occ_rows = flatten_occupancy_groups(occs)
    out: Dict[int, str] = {}
    for row in occ_rows:
        code = _to_int(row.get("Code"), default=0)
        desc = _clean_text(row.get("Description"))
        if code > 0 and desc:
            out[code] = desc
    return out


def _looks_like_exterior_wall_finish(item_desc: str) -> bool:
    text = _clean_text(item_desc).lower()
    return any(hint in text for hint in EXTERIOR_WALL_FINISH_HINTS)


def classify_material_entry(group_desc: str, item_desc: str) -> Optional[str]:
    text = group_desc.lower()
    if "cool" in text:
        return "cooling"
    if "heat" in text:
        return "heating"
    if "roof pitch" in text:
        return "roof_pitch"
    if "roof finish" in text:
        return "roof_finish"
    if "perimeter wall" in text and "interior" not in text:
        return "exterior_walls"
    if "wall structure" in text:
        return "exterior_walls"
    if "wall finish" in text and "interior" not in text:
        return "exterior_walls" if _looks_like_exterior_wall_finish(item_desc) else "interior_walls"
    if "perimeter wall interior" in text or "partition" in text or "interior wall" in text or "interior finish" in text or "basement walls" in text:
        return "interior_walls"
    if "ceiling" in text:
        return "ceilings"
    if "roof" in text:
        return "roof_finish"
    if "floor finish" in text or "structural floor" in text or "slab" in text:
        return "floors"
    return None


def classify_material_group(group_id: int, group_desc: str, item_desc: str) -> Optional[str]:
    category = MATERIAL_CATEGORY_BY_GROUP_ID.get(group_id)
    if category:
        return category
    return classify_material_entry(group_desc, item_desc)


def normalize_item_phrase(text: str) -> str:
    value = _clean_text(text)
    if not value:
        return ""

    value = value.replace("&", " and ")
    value = " ".join(value.split()).lower()
    if value in MATERIAL_PHRASE_OVERRIDES:
        return MATERIAL_PHRASE_OVERRIDES[value]

    if "," in value:
        parts = [p.strip() for p in value.split(",") if p.strip()]
        if len(parts) == 2:
            left, right = parts
            if f"{left}, {right}" in MATERIAL_PHRASE_OVERRIDES:
                return MATERIAL_PHRASE_OVERRIDES[f"{left}, {right}"]
            if f"{right}, {left}" in MATERIAL_PHRASE_OVERRIDES:
                return MATERIAL_PHRASE_OVERRIDES[f"{right}, {left}"]

            if " and " in right:
                value = f"{left} with {right}"
            else:
                value = f"{right} {left}"
        else:
            value = " ".join(parts)

    tokens = value.split()
    if len(tokens) == 2 and tokens[0] not in LEADING_MATERIAL_ADJECTIVES and tokens[1] in LEADING_MATERIAL_ADJECTIVES:
        value = f"{tokens[1]} {tokens[0]}"

    value = value.replace("single ply", "single-ply")
    value = value.replace("split face", "split-face")
    value = value.replace("sheetmetal", "sheet metal")
    value = value.replace("metal or other on frame siding", "metal siding on frame")
    value = value.replace("metal or other on masonry siding", "metal siding on masonry")
    value = value.replace("translucent panels fiberglass", "fiberglass translucent panels")
    value = value.replace("metal or other on girts siding", "metal siding on girts")
    value = value.replace("wood on frame siding", "wood siding")
    value = value.replace("wood on masonry siding", "wood siding")
    value = value.replace("gas oil or electric suspended unit heater", "suspended unit heaters")
    value = value.replace("concrete poured-in-place 7\" to 10\"", "poured-in-place concrete")
    value = value.replace("glass wall", "glass")
    value = value.replace("stucco on masonry", "stucco")
    value = value.replace("stucco on frame", "stucco")
    value = value.replace("forced cool air", "forced-air systems")
    value = value.replace("rooftop unit", "rooftop HVAC units")
    value = value.replace("thru-wall units", "thru-wall HVAC units")

    if "studs" in value and "girts" in value:
        return "studs and girts"

    if value == "acoustical suspended":
        return "suspended acoustical tile"
    if value == "suspended acoustical":
        return "suspended acoustical tile"
    if value == "none":
        return ""

    return value


def normalize_occupancy_phrase(text: str) -> str:
    value = _clean_text(text)
    if not value:
        return ""

    value = value.replace("&", " and ")
    value = " ".join(value.split()).lower()
    value = value.replace("manufacturing, light", "light manufacturing")
    value = value.replace("warehouse, light", "light warehouse")
    value = value.replace("office, low-rise", "office")
    value = value.replace("office, mid-rise", "mid-rise office")
    value = value.replace("basement, finished", "finished basement")
    value = value.replace("basement, partially finished", "partially finished basement")
    value = value.replace("basement, unfinished", "unfinished basement")
    value = value.replace("utility building", "utility")
    return OCCUPANCY_PHRASE_OVERRIDES.get(value, value)


def is_roof_pitch_phrase(text: str) -> bool:
    value = _clean_text(text).lower()
    if value in {"flat", "low pitch", "moderate pitch", "steep pitch"}:
        return True
    if "pitch" in value:
        return True
    if value.startswith("low ") and "pitch" not in value:
        return True
    if value.startswith("steep ") and "pitch" not in value:
        return True
    return False


def aggregate_normalized_bucket(bucket: Dict[str, float]) -> Dict[str, float]:
    aggregated: Dict[str, float] = defaultdict(float)
    for phrase, weight in bucket.items():
        normalized = normalize_item_phrase(phrase)
        if not normalized:
            continue
        aggregated[normalized] += weight
    return dict(aggregated)


def _significant_phrase_weights(
    bucket: Dict[str, float],
    *,
    limit: int = 4,
    min_share: float = 0.05,
) -> List[tuple[str, float]]:
    aggregated = aggregate_normalized_bucket(bucket)
    if not aggregated:
        return []

    if "suspended acoustical tile" in aggregated and "acoustical tile" in aggregated:
        aggregated.pop("acoustical tile", None)

    ranked = sorted(aggregated.items(), key=lambda kv: (-kv[1], kv[0].lower()))
    total = sum(weight for _phrase, weight in ranked)
    selected: List[tuple[str, float]] = []

    for idx, (phrase, weight) in enumerate(ranked):
        share = (weight / total) if total > 0 else 0.0
        if idx == 0 or share >= min_share:
            selected.append((phrase, weight))
        if len(selected) >= limit:
            break

    return selected


def cleaned_top_phrases(bucket: Dict[str, float], limit: int = 4) -> List[str]:
    return [phrase for phrase, _weight in _significant_phrase_weights(bucket, limit=limit)]


def has_single_full_coverage_material(bucket: Dict[str, float]) -> bool:
    raw_total = sum(float(weight) for weight in bucket.values() if float(weight) > 0)
    aggregated = aggregate_normalized_bucket(bucket)
    if raw_total <= 0 or len(aggregated) != 1:
        return False
    only_weight = next(iter(aggregated.values()))
    return abs(float(only_weight) - raw_total) < 1e-6


def filtered_phrases_for_category(category: str, bucket: Dict[str, float], limit: int = 4) -> List[str]:
    phrases = cleaned_top_phrases(bucket, limit=limit)
    if category in {"exterior_walls", "interior_walls"}:
        phrases = [phrase for phrase in phrases if phrase not in GENERIC_WALL_PHRASES]
    return phrases


def sentence_case_preserve(text: str) -> str:
    value = _clean_text(text)
    if not value:
        return ""
    return value[0].upper() + value[1:]


def indefinite_article(phrase: str) -> str:
    value = _clean_text(phrase).lower()
    if not value:
        return "a"
    if value.startswith(("one", "once")):
        return "a"
    if value.startswith(("honest", "hour", "heir")):
        return "an"
    if value.startswith(("uni", "use", "euro")):
        return "a"
    return "an" if value[0] in "aeiou" else "a"


def summarize_use(occupancy_weights: Dict[str, float]) -> Optional[str]:
    if not occupancy_weights:
        return None
    primary = normalize_occupancy_phrase(max(occupancy_weights.items(), key=lambda kv: kv[1])[0])
    if "warehouse" in primary:
        return "warehouse"
    if "manufact" in primary or "production" in primary:
        return "manufacturing"
    if "office" in primary:
        return "office"
    if "laboratory" in primary or "lab" in primary:
        return "laboratory"
    return None


def dominant_primary_occupancy(occupancy_weights: Dict[str, float], threshold: float = 0.80) -> Optional[str]:
    if not occupancy_weights:
        return None
    total = sum(float(v) for v in occupancy_weights.values())
    if total <= 0:
        return None
    name, weight = max(occupancy_weights.items(), key=lambda kv: kv[1])
    if float(weight) / total < threshold:
        return None
    return normalize_occupancy_phrase(name)


def intro_sentence(
    building_name: str,
    total_sf: float,
    story_values: List[int],
    occupancy_weights: Dict[str, float],
    primary_occupancy: Optional[str] = None,
) -> str:
    story_values = sorted({s for s in story_values if s > 0})
    use_phrase = primary_occupancy or summarize_use(occupancy_weights)

    if len(story_values) == 1:
        story_text = f"{number_word(story_values[0])}-story"
        if use_phrase:
            article = indefinite_article(f"{story_text} {use_phrase} building")
            return (
                f"{building_name} is {article} {story_text} {use_phrase} building with an approximate total area "
                f"of {format_area(total_sf)} square feet (SF)."
            )
        return (
            f"{building_name} is a {story_text} building with an approximate total area "
            f"of {format_area(total_sf)} square feet (SF)."
        )

    if story_values:
        if use_phrase:
            article = indefinite_article(use_phrase)
            return (
                f"{building_name} is {article} {use_phrase} building with an approximate total area of {format_area(total_sf)} square feet (SF). "
                f"Story counts range from {number_word(min(story_values))} to {number_word(max(story_values))} stories "
                f"depending on section."
            )
        return (
            f"{building_name} is a building with an approximate total area of {format_area(total_sf)} square feet (SF). "
            f"Story counts range from {number_word(min(story_values))} to {number_word(max(story_values))} stories "
            f"depending on section."
        )

    return f"{building_name} has an approximate total area of {format_area(total_sf)} square feet (SF)."


def construction_sentence(construction_weights: Dict[int, float]) -> Optional[str]:
    if not construction_weights:
        return None
    ordered = [ISO_CONSTRUCTION_MAP.get(code, f"Construction Code {code}") for code, _ in sorted(construction_weights.items(), key=lambda kv: (-kv[1], kv[0]))]
    if len(ordered) == 1:
        return f"The building is of {ordered[0]} construction."
    return f"The building consists of {oxford_join(ordered)} construction types."


def occupancy_sentence(occupancy_weights: Dict[str, float], primary_occupancy: Optional[str] = None) -> Optional[str]:
    labels = [
        normalize_occupancy_phrase(name)
        for name, _ in sorted(occupancy_weights.items(), key=lambda kv: (-kv[1], kv[0].lower()))
    ]
    labels = list(dict.fromkeys([label for label in labels if label]))
    if primary_occupancy:
        labels = [label for label in labels if label != primary_occupancy]
    if len(labels) <= 0:
        return None
    prefix = "Building occupancies also include" if primary_occupancy else "Building occupancies include"
    return f"{prefix} {oxford_join(labels)}."


def height_sentence(heights: List[float]) -> Optional[str]:
    usable = sorted({round(h, 2) for h in heights if h > 0})
    if not usable:
        return None
    if len(usable) == 1:
        return f"The average story height is approximately {format_height(usable[0])}."
    return f"Story heights range from approximately {format_height(min(usable))} to {format_height(max(usable))}."


def material_sentence(bucket: Dict[str, float], prefix: str, category: str) -> Optional[str]:
    phrases = filtered_phrases_for_category(category, bucket)
    if not phrases:
        return None
    plural_prefix = prefix.replace(" primarily include", " consist primarily of")
    plural_prefix = plural_prefix.replace(" primarily includes", " consists primarily of")
    if len(phrases) == 1 and has_single_full_coverage_material(bucket):
        singular_prefix = plural_prefix.replace(" consist primarily of", " consist of")
        singular_prefix = singular_prefix.replace(" consists primarily of", " consists of")
        return f"{singular_prefix} {phrases[0]}."
    return f"{plural_prefix} {oxford_join(phrases)}."


def roof_sentence(roof_finish_bucket: Dict[str, float], roof_pitch_bucket: Dict[str, float]) -> Optional[str]:
    covering = cleaned_top_phrases(roof_finish_bucket)
    pitch = [p for p in cleaned_top_phrases(roof_pitch_bucket, limit=2) if is_roof_pitch_phrase(p)]

    sentence = ""
    if covering:
        if len(covering) == 1 and has_single_full_coverage_material(roof_finish_bucket):
            sentence = f"The roof construction consists of {covering[0]}"
        else:
            sentence = f"The roof construction consists primarily of {oxford_join(covering)}"

    if pitch:
        pitch_phrase = pitch[0]
        if pitch_phrase == "flat":
            return (sentence + ", and is flat." if sentence else "The roof is flat.")
        pitch_phrase = pitch_phrase.replace(" (2:12 to 6:12 pitch)", "")
        pitch_phrase = pitch_phrase.replace(" pitch", "")
        return (
            sentence + f", and has a {pitch_phrase} pitch."
            if sentence
            else f"The roof has a {pitch_phrase} pitch."
        )

    return sentence + "." if sentence else None


def _split_primary_secondary(items: List[tuple[str, float]], ratio: float = 0.75) -> tuple[List[str], List[str]]:
    if not items:
        return [], []
    top_weight = items[0][1]
    primary = [phrase for phrase, weight in items if top_weight > 0 and weight >= top_weight * ratio]
    secondary = [phrase for phrase, _weight in items if phrase not in primary]
    return primary, secondary


def hvac_sentence(
    heating_total: float,
    cooling_total: float,
    heating_bucket: Dict[str, float],
    cooling_bucket: Dict[str, float],
) -> str:
    has_heat = heating_total > 0
    has_cooling = cooling_total > 0

    heat_items = _significant_phrase_weights(heating_bucket) if has_heat else []
    cool_items = _significant_phrase_weights(cooling_bucket) if has_cooling else []
    heat_phrases = [phrase for phrase, _weight in heat_items]
    cool_phrases = [phrase for phrase, _weight in cool_items]

    if has_heat and has_cooling:
        common_phrases = [phrase for phrase in heat_phrases if phrase in cool_phrases]
        heat_only = [phrase for phrase in heat_phrases if phrase not in common_phrases]
        cool_only = [phrase for phrase in cool_phrases if phrase not in common_phrases]

        if common_phrases:
            common_weight_map = {phrase: max(dict(heat_items).get(phrase, 0.0), dict(cool_items).get(phrase, 0.0)) for phrase in common_phrases}
            ranked_common = sorted(common_weight_map.items(), key=lambda kv: (-kv[1], kv[0].lower()))
            primary_common, secondary_common = _split_primary_secondary(ranked_common)

            sentence = f"Heating and cooling are primarily provided by {oxford_join(primary_common)}"
            tail_parts: List[str] = []
            if secondary_common:
                tail_parts.append(f"additional areas served by {oxford_join(secondary_common)}")
            if heat_only:
                tail_parts.append(f"certain areas heated by {oxford_join(heat_only)}")
            if cool_only:
                tail_parts.append(f"certain areas cooled by {oxford_join(cool_only)}")
            if tail_parts:
                return sentence + ", with " + oxford_join(tail_parts) + "."
            return sentence + "."
        if heat_phrases and cool_phrases:
            heat_primary, heat_secondary = _split_primary_secondary(heat_items)
            cool_primary, cool_secondary = _split_primary_secondary(cool_items)
            sentence = (
                f"Heating is provided primarily by {oxford_join(heat_primary)}, while cooling is provided primarily by "
                f"{oxford_join(cool_primary)}"
            )
            tail_parts: List[str] = []
            if heat_secondary:
                tail_parts.append(f"certain areas heated by {oxford_join(heat_secondary)}")
            if cool_secondary:
                tail_parts.append(f"certain areas cooled by {oxford_join(cool_secondary)}")
            if tail_parts:
                return sentence + ", with " + oxford_join(tail_parts) + "."
            return sentence + "."
        return "The building has both heating and cooling."
    if has_heat:
        if heat_items:
            heat_primary, heat_secondary = _split_primary_secondary(heat_items)
            sentence = f"Heating is provided primarily by {oxford_join(heat_primary)}"
            if heat_secondary:
                sentence += f", with certain areas heated by {oxford_join(heat_secondary)}"
            return sentence + ", with no cooling."
        return "The building has heating but no cooling."
    if has_cooling:
        if cool_items:
            cool_primary, cool_secondary = _split_primary_secondary(cool_items)
            sentence = f"Cooling is provided primarily by {oxford_join(cool_primary)}"
            if cool_secondary:
                sentence += f", with certain areas cooled by {oxford_join(cool_secondary)}"
            return sentence + ", with no heating."
        return "The building has cooling but no heating."
    return "There is no heating or cooling."


def fire_sentence(sprinklers: float, fire_alarm: float, detection: float) -> str:
    has_sprinklers = sprinklers > 0
    has_alarm = fire_alarm > 0
    has_detection = detection > 0

    if has_sprinklers and (has_alarm or has_detection):
        return "The building is protected by sprinklers and fire alarm/detection systems."
    if has_sprinklers:
        return "The building is protected by sprinklers."
    if has_alarm and has_detection:
        return "The building has fire alarm and detection systems but is not protected by sprinklers."
    if has_alarm:
        return "The building has a fire alarm system but is not protected by sprinklers."
    if has_detection:
        return "The building has fire detection but is not protected by sprinklers."
    return "The building is not protected by sprinklers."


def flatten_section_materials(
    section: Dict[str, Any],
    group_desc_by_id: Dict[int, str],
    item_desc_by_key: Dict[tuple[int, int], str],
) -> List[Dict[str, Any]]:
    materials = [mat for mat in (section.get("Materials") or []) if isinstance(mat, dict)]
    if not materials:
        return []

    grouped: Dict[tuple[int, int], List[Dict[str, Any]]] = defaultdict(list)
    for mat in materials:
        group_id = _to_int(mat.get("GroupID"), default=0)
        item_id = _to_int(mat.get("ItemID"), default=0)
        if group_id <= 0 or item_id <= 0:
            continue
        grouped[(group_id, item_id)].append(mat)

    flattened: List[Dict[str, Any]] = []
    for (group_id, item_id), rows in grouped.items():
        user_rows = [row for row in rows if _to_int(row.get("Type"), default=0) > 0]
        default_rows = [row for row in rows if _to_int(row.get("Type"), default=0) == 0]
        selected = (user_rows or default_rows or rows)[-1]
        selected_type = _to_int(selected.get("Type"), default=0)
        selected_value = _to_float(selected.get("Value"), default=0.0)
        group_desc = group_desc_by_id.get(group_id, "")
        item_desc = item_desc_by_key.get((group_id, item_id), f"Item {item_id}")
        category = classify_material_group(group_id, group_desc, item_desc)
        is_positive = selected_value > 0
        is_narrative = bool(category in NARRATIVE_MATERIAL_CATEGORIES and is_positive)

        flattened.append({
            "GroupID": group_id,
            "ItemID": item_id,
            "Value": selected_value,
            "Type": selected_type,
            "ValueType": _to_int(selected.get("ValueType"), default=0),
            "GroupDescription": group_desc,
            "ItemDescription": item_desc,
            "Category": category or "",
            "Included": is_positive,
            "Narrative": is_narrative,
            "SourceRows": len(rows),
            "HadUserOverride": bool(user_rows),
        })

    return sorted(flattened, key=lambda row: (_to_int(row.get("GroupID")), _to_int(row.get("ItemID"))))


def effective_section_materials(
    section: Dict[str, Any],
    group_desc_by_id: Dict[int, str],
    item_desc_by_key: Dict[tuple[int, int], str],
) -> List[Dict[str, Any]]:
    return [
        row for row in flatten_section_materials(section, group_desc_by_id, item_desc_by_key)
        if row.get("Narrative")
    ]


def should_suppress_detail(building_name: str, total_sf: float, category: str) -> bool:
    name = _clean_text(building_name).lower()
    is_tiny = total_sf > 0 and total_sf <= 750
    light_structure_keywords = ("canopy", "shed", "guard house", "gate house", "generator house", "pump house")
    is_light_structure = any(keyword in name for keyword in light_structure_keywords)

    if category == "interior_walls" and (is_tiny or is_light_structure):
        return True
    if category in {"floors", "ceilings"} and is_light_structure:
        return True
    return False


def build_building_writeup(
    building: Dict[str, Any],
    occupancy_desc_by_code: Dict[int, str],
    group_desc_by_id: Dict[int, str],
    item_desc_by_key: Dict[tuple[int, int], str],
) -> Dict[str, Any]:
    sections = building.get("Sections") or []
    total_sf = 0.0
    story_values: List[int] = []
    occupancy_weights: Dict[str, float] = defaultdict(float)
    construction_weights: Dict[int, float] = defaultdict(float)
    heights: List[float] = []
    material_buckets: Dict[str, Dict[str, float]] = {
        "roof_finish": defaultdict(float),
        "roof_pitch": defaultdict(float),
        "floors": defaultdict(float),
        "ceilings": defaultdict(float),
        "exterior_walls": defaultdict(float),
        "interior_walls": defaultdict(float),
        "interior_wall_structure": defaultdict(float),
        "heating": defaultdict(float),
        "cooling": defaultdict(float),
        "electrical": defaultdict(float),
        "fire_protection": defaultdict(float),
        "plumbing": defaultdict(float),
        "elevators": defaultdict(float),
        "wall_openings": defaultdict(float),
        "total_length": defaultdict(float),
    }
    flattened_materials: List[Dict[str, Any]] = []
    heating_total = 0.0
    cooling_total = 0.0
    sprinklers = 0.0
    fire_alarm = 0.0
    detection = 0.0

    for section in sections:
        sec_area = _to_float(section.get("GrossFloorArea"), default=0.0)
        total_sf += sec_area

        stories = _to_int(section.get("Stories"), default=0)
        if stories > 0:
            story_values.append(stories)

        occ_block = section.get("Occupancies") or {}
        for occ in occ_block.get("Occupancies") or []:
            occ_code = _to_int(occ.get("Code"), default=0)
            occ_desc = occupancy_desc_by_code.get(occ_code, f"Occupancy {occ_code}")
            occ_desc = normalize_occupancy_phrase(occ_desc)
            occ_pct = _to_float(occ.get("Percent"), default=0.0)
            weight = sec_area * occ_pct if sec_area > 0 and occ_pct > 0 else max(sec_area, occ_pct, 1.0)
            occupancy_weights[occ_desc] += weight
            height = _to_float(occ.get("Height"), default=0.0)
            if height > 0:
                heights.append(height)

        ct_block = section.get("ConstructionTypes") or {}
        for ct in ct_block.get("ConstructionTypes") or []:
            code = _to_int(ct.get("ConstructionCode"), default=0)
            pct = _to_float(ct.get("Percent"), default=0.0)
            weight = sec_area * pct if sec_area > 0 and pct > 0 else max(sec_area, pct, 1.0)
            if code > 0:
                construction_weights[code] += weight

        totals = section.get("Totals") or {}
        heating_total += _to_float(totals.get("Heating"), default=0.0) + _to_float(totals.get("BasementHeating"), default=0.0)
        cooling_total += _to_float(totals.get("Cooling"), default=0.0) + _to_float(totals.get("BasementCooling"), default=0.0)
        sprinklers += _to_float(totals.get("SprinklerSystem"), default=0.0) + _to_float(totals.get("BasementSprinklerSystem"), default=0.0)
        fire_alarm += _to_float(totals.get("FireAlarmSystem"), default=0.0) + _to_float(totals.get("BasementFireAlarmSystem"), default=0.0)
        detection += _to_float(totals.get("AutoFireDetection"), default=0.0) + _to_float(totals.get("BasementAutoFireDetection"), default=0.0)

        section_materials = flatten_section_materials(section, group_desc_by_id, item_desc_by_key)
        flattened_materials.extend(section_materials)

        for mat in section_materials:
            group_id = _to_int(mat.get("GroupID"), default=0)
            item_id = _to_int(mat.get("ItemID"), default=0)
            applied_value = _to_float(mat.get("Value"), default=0.0)
            if group_id <= 0 or item_id <= 0 or applied_value <= 0 or not mat.get("Narrative"):
                continue

            item_desc = _clean_text(mat.get("ItemDescription"))
            category = _clean_text(mat.get("Category"))
            if not category:
                continue

            if item_desc:
                material_buckets[category][item_desc] += applied_value

    building_name = building_display_name(building)
    primary_occupancy = dominant_primary_occupancy(occupancy_weights)
    floor_sentence = None if should_suppress_detail(building_name, total_sf, "floors") else material_sentence(
        material_buckets["floors"], "Floor finishes primarily include", "floors"
    )
    ceiling_sentence = None if should_suppress_detail(building_name, total_sf, "ceilings") else material_sentence(
        material_buckets["ceilings"], "Ceiling finishes primarily include", "ceilings"
    )
    interior_wall_sentence = None if should_suppress_detail(building_name, total_sf, "interior_walls") else material_sentence(
        material_buckets["interior_walls"], "Interior wall finishes primarily include", "interior_walls"
    )
    sentences = [
        intro_sentence(building_name, total_sf, story_values, occupancy_weights, primary_occupancy),
        construction_sentence(construction_weights),
        occupancy_sentence(occupancy_weights, primary_occupancy),
        height_sentence(heights),
        roof_sentence(material_buckets["roof_finish"], material_buckets["roof_pitch"]),
        floor_sentence,
        ceiling_sentence,
        material_sentence(material_buckets["exterior_walls"], "Exterior walls primarily include", "exterior_walls"),
        interior_wall_sentence,
        hvac_sentence(
            heating_total,
            cooling_total,
            material_buckets["heating"],
            material_buckets["cooling"],
        ),
        fire_sentence(sprinklers, fire_alarm, detection),
    ]

    paragraph = " ".join(sentence for sentence in sentences if sentence)
    return {
        "building_name": building_name,
        "paragraph": paragraph,
        "total_sf": total_sf,
        "story_values": story_values,
        "occupancy_weights": dict(occupancy_weights),
        "construction_weights": dict(construction_weights),
        "heights": heights,
        "material_buckets_raw": {k: dict(v) for k, v in material_buckets.items()},
        "material_buckets_normalized": {
            k: aggregate_normalized_bucket(v) for k, v in material_buckets.items()
        },
        "flattened_materials": flattened_materials,
        "heating_total": heating_total,
        "cooling_total": cooling_total,
        "sprinklers": sprinklers,
        "fire_alarm": fire_alarm,
        "detection": detection,
    }


def _output_paths(out_path: str) -> tuple[str, str, str]:
    abs_out = os.path.abspath(out_path)
    root, ext = os.path.splitext(abs_out)
    ext = ext.lower()

    if ext == ".docx":
        docx_path = abs_out
        txt_path = root + ".txt"
    else:
        txt_path = abs_out if ext == ".txt" else abs_out + ".txt"
        docx_path = os.path.splitext(txt_path)[0] + ".docx"

    audit_path = os.path.splitext(txt_path)[0] + "_audit.txt"
    return txt_path, docx_path, audit_path


def write_output_file(out_path: str, valuation_name: str, paragraphs: List[str]) -> str:
    txt_path, _docx_path, _audit_path = _output_paths(out_path)
    os.makedirs(os.path.dirname(txt_path), exist_ok=True)
    generated_at = datetime.now().strftime("%Y-%m-%d %I:%M:%S %p")
    lines = [
        "Cotality Building Write-Ups",
        f"Valuation Name: {valuation_name}",
        f"Generated: {generated_at}",
        "",
    ]

    for paragraph in paragraphs:
        lines.append(paragraph)
        lines.append("")

    with open(txt_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines).rstrip() + "\n")

    return txt_path


def write_docx_file(out_path: str, valuation_name: str, analyses: List[Dict[str, Any]]) -> str:
    if Document is None:
        raise RuntimeError(
            "Missing dependency: python-docx. Install it with `python -m pip install -r requirements.txt`."
        )

    _txt_path, docx_path, _audit_path = _output_paths(out_path)
    os.makedirs(os.path.dirname(docx_path), exist_ok=True)
    generated_at = datetime.now().strftime("%Y-%m-%d %I:%M:%S %p")

    doc = Document()
    doc.add_heading(valuation_name, level=0)
    doc.add_paragraph("Cotality Building Write-Ups")
    doc.add_paragraph(f"Generated: {generated_at}")

    for analysis in analyses:
        building_name = _clean_text(analysis.get("building_name"))
        paragraph_text = _clean_text(analysis.get("paragraph"))

        para = doc.add_paragraph()
        if building_name and paragraph_text.startswith(building_name):
            name_prefix = ""
            bold_name = building_name
            if building_name.lower().startswith("the "):
                name_prefix = building_name[:4]
                bold_name = building_name[4:]

            if name_prefix:
                para.add_run(name_prefix)
            if bold_name:
                name_run = para.add_run(bold_name)
                name_run.bold = True

            remainder = paragraph_text[len(building_name):]
            if remainder:
                para.add_run(remainder)
        else:
            para.add_run(paragraph_text)

    doc.save(docx_path)
    return docx_path


def write_audit_file(out_path: str, valuation_name: str, analyses: List[Dict[str, Any]]) -> str:
    _txt_path, _docx_path, audit_path = _output_paths(out_path)
    generated_at = datetime.now().strftime("%Y-%m-%d %I:%M:%S %p")

    def write_weight_block(lines: List[str], title: str, bucket: Dict[str, float]) -> None:
        lines.append(title)
        if not bucket:
            lines.append("  (none)")
            return
        for name, weight in sorted(bucket.items(), key=lambda kv: (-kv[1], kv[0].lower())):
            lines.append(f"  {name}: {weight:,.2f}")

    def write_flattened_materials(lines: List[str], materials: List[Dict[str, Any]]) -> None:
        lines.append("Flattened Materials:")
        if not materials:
            lines.append("  (none)")
            return
        lines.append("  Group | Item | Type | Value | Included | BWU | Category | Group Description | Item Description")
        for mat in materials:
            group_id = _to_int(mat.get("GroupID"), default=0)
            item_id = _to_int(mat.get("ItemID"), default=0)
            type_id = _to_int(mat.get("Type"), default=0)
            value = _to_float(mat.get("Value"), default=0.0)
            included = "yes" if mat.get("Included") else "no"
            narrative = "yes" if mat.get("Narrative") else "no"
            category = _clean_text(mat.get("Category")) or "(unmapped)"
            group_desc = _clean_text(mat.get("GroupDescription")) or "(unknown)"
            item_desc = _clean_text(mat.get("ItemDescription")) or "(unknown)"
            override_note = " user" if mat.get("HadUserOverride") else " default"
            lines.append(
                f"  {group_id:>5} | {item_id:>4} | {type_id}{override_note:<8} | {value:>8,.2f} | "
                f"{included:^8} | {narrative:^3} | {category} | {group_desc} | {item_desc}"
            )

    lines = [
        "Cotality Building Write-Up Audit",
        f"Valuation Name: {valuation_name}",
        f"Generated: {generated_at}",
        "",
    ]

    for analysis in analyses:
        lines.append(f"Building: {analysis['building_name']}")
        lines.append(f"Paragraph: {analysis['paragraph']}")
        lines.append(f"Total SF: {analysis['total_sf']:,.0f}")
        if analysis["story_values"]:
            lines.append(f"Stories: {', '.join(str(v) for v in sorted(set(analysis['story_values'])))}")
        if analysis["heights"]:
            uniq_heights = sorted({round(v, 2) for v in analysis["heights"] if v > 0})
            lines.append(f"Heights: {', '.join(format_height(v) for v in uniq_heights)}")
        lines.append(
            f"Systems Totals: heating={analysis['heating_total']:,.2f}, cooling={analysis['cooling_total']:,.2f}, "
            f"sprinklers={analysis['sprinklers']:,.2f}, fire_alarm={analysis['fire_alarm']:,.2f}, detection={analysis['detection']:,.2f}"
        )
        write_weight_block(lines, "Occupancy Weights:", analysis["occupancy_weights"])
        write_weight_block(lines, "Construction Weights:", {ISO_CONSTRUCTION_MAP.get(int(k), str(k)): v for k, v in analysis["construction_weights"].items()})

        for category in ["roof_finish", "roof_pitch", "floors", "ceilings", "exterior_walls", "interior_walls", "heating", "cooling"]:
            pretty = category.replace("_", " ").title()
            write_weight_block(lines, f"{pretty} Raw:", analysis["material_buckets_raw"].get(category, {}))
            write_weight_block(lines, f"{pretty} Normalized:", analysis["material_buckets_normalized"].get(category, {}))
        write_flattened_materials(lines, analysis.get("flattened_materials", []))
        lines.append("")

    with open(audit_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines).rstrip() + "\n")

    return audit_path


def main() -> None:
    # Usage:
    # python CoreLogic_BuildingWriteups.py "C:\\path\\writeups.txt" "Valuation Name"
    if len(sys.argv) < 3:
        raise RuntimeError(
            'Usage: python CoreLogic_BuildingWriteups.py "C:\\path\\writeups.txt" "Valuation Name"'
        )

    out_path = _clean_text(sys.argv[1])
    valuation_name = _clean_text(sys.argv[2])

    if not out_path:
        raise RuntimeError("Output write-up path is required.")
    if not valuation_name:
        raise RuntimeError("Valuation Name is required.")

    token = get_security_token()
    material_groups = get_material_groups(token)
    occupancies = get_occupancy_groups(token)
    valuation_resp = get_valuation_by_policy_number(token, valuation_name)
    valuation = valuation_resp["Valuation"]

    occupancy_desc_by_code = build_occupancy_lookup(occupancies)
    group_desc_by_id, item_desc_by_key = build_material_lookup(material_groups)

    paragraphs: List[str] = []
    analyses: List[Dict[str, Any]] = []
    for location in valuation.get("Locations") or []:
        for building in location.get("Buildings") or []:
            analysis = build_building_writeup(
                building,
                occupancy_desc_by_code=occupancy_desc_by_code,
                group_desc_by_id=group_desc_by_id,
                item_desc_by_key=item_desc_by_key,
            )
            analyses.append(analysis)

    analyses.sort(key=lambda item: (-float(item.get("total_sf", 0.0)), _clean_text(item.get("building_name")).lower()))
    paragraphs = [analysis["paragraph"] for analysis in analyses]

    if not paragraphs:
        raise RuntimeError("No buildings were returned for the valuation.")

    written = write_output_file(out_path, valuation_name, paragraphs)
    audit_written = write_audit_file(out_path, valuation_name, analyses)
    docx_written = None
    if Document is None:
        print("Building write-ups DOCX skipped: Missing dependency python-docx. Install it with `python -m pip install -r requirements.txt`.")
    else:
        docx_written = write_docx_file(out_path, valuation_name, analyses)
    print(f"Building write-ups built: {written}")
    if docx_written:
        print(f"Building write-ups DOCX built: {docx_written}")
    print(f"Building write-up audit built: {audit_written}")


if __name__ == "__main__":
    main()
