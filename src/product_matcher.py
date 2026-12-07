"""
Intelligent product matching engine combining text normalization, Hindi/English
pack-size parsing, RapidFuzz multi-metric fuzzy scoring, attribute validation,
and ambiguity detection.
"""

from __future__ import annotations

import logging
import re
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Set, Tuple

from rapidfuzz import fuzz

import config
from src.data_loader import LoadedDataset
from src.data_validator import ValidationResult

logger = logging.getLogger(__name__)


@dataclass
class PackAttribute:
    """Normalized physical quantity/unit representation for a product variant."""

    family: str              # "weight", "volume", "count", "bundle", "punnet", "pack", "box", "unknown"
    base_value: Optional[float]  # value in canonical base unit (gm, ml, piece, etc.)
    raw_qty: Optional[float]
    raw_unit: str
    display: str


@dataclass
class CandidateScore:
    """Detailed match breakdown between one Farmer row and one Catalogue row."""

    cat_row_idx: int
    cat_product_id: str
    cat_parent_name: str
    cat_child_name: str
    cat_display_name: str
    cat_pack: PackAttribute
    token_sort_score: float
    token_set_score: float
    wratio_score: float
    alias_score: float
    base_text_score: float
    attribute_adjustment: float
    final_score: float
    match_method: str
    attribute_note: str
    unmatched_tokens: List[str] = field(default_factory=list)


@dataclass
class MatchDecision:
    """Final classification for a single Farmer Extract record."""

    farmer_row_idx: int
    farmer_product_name: str
    farmer_category: str
    farmer_pack: PackAttribute
    farmer_sale_price: Optional[float]
    farmer_mrp: Optional[float]
    farmer_delivered_qty: Optional[float]
    status: str                  # "AUTO_MATCH" | "MANUAL_REVIEW" | "UNMATCHED"
    best_candidate: Optional[CandidateScore]
    second_best_candidate: Optional[CandidateScore]
    reason: str


def _safe_str(val: Any) -> str:
    if val is None:
        return ""
    try:
        import pandas as pd
        if isinstance(val, float) and pd.isna(val):
            return ""
    except Exception:
        pass
    return str(val).strip()


def _singularize(token: str) -> str:
    """Light, deterministic singularization for English produce/grocery nouns."""
    if token in config.SPELLING_NORMALIZATION:
        return config.SPELLING_NORMALIZATION[token]
    if len(token) <= 3:
        return token
    if token.endswith("ies") and len(token) > 4:
        cand = token[:-3] + "y"
        return config.SPELLING_NORMALIZATION.get(cand, cand)
    if token.endswith("oes") and len(token) > 4:
        cand = token[:-2]
        return config.SPELLING_NORMALIZATION.get(cand, cand)
    if token.endswith("ves") and len(token) > 4:
        cand = token[:-3] + "f"
        return config.SPELLING_NORMALIZATION.get(cand, cand)
    if token.endswith("s") and not token.endswith(("ss", "us", "is")):
        cand = token[:-1]
        return config.SPELLING_NORMALIZATION.get(cand, cand)
    return token


def _clean_segment(text: str, strip_noise: bool = True) -> Tuple[str, List[str]]:
    """Normalize a single product name or alias into clean ASCII tokens."""
    # Remove non-ASCII scripts (e.g. Devanagari Hindi labels) while keeping Latin & digits
    ascii_only = re.sub(r"[^\x00-\x7F]+", " ", text)
    # Remove parenthetical usage phrases like "(For Curry)" or "(Rs 25 refund ...)"
    if strip_noise:
        ascii_only = re.sub(r"\(\s*(?:for|rs\.?)\s+[^)]*\)", " ", ascii_only, flags=re.IGNORECASE)
    # Remove embedded inline weights like "450-550 gm", "1 pc", "250gm", "1.5 kg", "rs 799 / 5 kg"
    ascii_only = re.sub(
        r"\b\d+(?:\.\d+)?\s*(?:-|to)?\s*(?:\d+(?:\.\d+)?\s*)?(?:gm|gms|g|kg|kgs|kilo|ml|ltr|l|pc|pcs|piece|pieces|rs)\b",
        " ",
        ascii_only,
        flags=re.IGNORECASE,
    )
    ascii_only = re.sub(r"[^a-zA-Z0-9\s]", " ", ascii_only).lower()

    tokens: List[str] = []
    for raw_tok in ascii_only.split():
        if raw_tok.isdigit():
            continue
        norm_tok = _singularize(raw_tok)
        if strip_noise and norm_tok in config.SAFE_NOISE_WORDS:
            continue
        if norm_tok and norm_tok not in tokens:
            tokens.append(norm_tok)

    return " ".join(tokens), tokens


def normalize_product_text(raw_name: str) -> Tuple[str, List[str], List[str]]:
    """
    Normalize a product name into:
    - full_clean: normalized full product name
    - tokens: ordered list of normalized unique tokens
    - aliases: normalized slash-separated alias strings (e.g. "Palak / Spinach" -> ["palak", "spinach"])
    """
    if not raw_name:
        return "", [], []

    # Strip trailing arrow symbols and parenthetical promotional notes if needed,
    # while keeping slash-separated aliases intact.
    raw_clean_arrows = re.sub(r"(?:==>+|=>|->)", " ", raw_name)

    # Extract slash-separated aliases from the original text before flattening slashes
    slash_parts = [p.strip() for p in re.split(r"[/|]", raw_clean_arrows) if p.strip()]
    aliases: List[str] = []
    for part in slash_parts:
        alias_str, _ = _clean_segment(part, strip_noise=True)
        if alias_str and alias_str not in aliases:
            aliases.append(alias_str)

    # Also add a parenthetical-stripped form (e.g., "Toor (Arhar) Daal" -> "toor dal",
    # "Sona Masuri Rice - (Semi-Polished" -> "sona masuri rice")
    no_parens_raw = re.sub(r"\([^)]*\)?", " ", raw_clean_arrows)
    no_parens_clean, _ = _clean_segment(no_parens_raw, strip_noise=True)
    if no_parens_clean and no_parens_clean not in aliases:
        aliases.append(no_parens_clean)

    full_clean, tokens = _clean_segment(raw_clean_arrows, strip_noise=True)
    if not full_clean and raw_name:
        # Fallback if all tokens were considered noise
        full_clean, tokens = _clean_segment(raw_clean_arrows, strip_noise=False)

    return full_clean, tokens, aliases


def _extract_child_variant_tokens(child_name: str) -> List[str]:
    """Extract meaningful variant keywords from child_product_name (e.g., Little, Split, Red)."""
    if not child_name or child_name.strip() == "-":
        return []
    _, raw_tokens = _clean_segment(child_name, strip_noise=True)
    variant_tokens: List[str] = []
    for tok in raw_tokens:
        if tok in config.CHILD_NUMBER_NOISE_WORDS:
            continue
        # Handle concatenated tokens like "browntop" -> also allow matching "brown top"
        if tok == "browntop":
            for sub in ("brown", "top", "browntop"):
                if sub not in variant_tokens:
                    variant_tokens.append(sub)
        elif tok not in variant_tokens:
            variant_tokens.append(tok)
    return variant_tokens


def _canonicalize_unit(unit_raw: str) -> Tuple[Optional[float], str]:
    """Parse unit strings including combined forms like '250gm'."""
    u = _safe_str(unit_raw).lower().strip()
    if not u:
        return None, ""
    m = re.match(r"^(\d+(?:\.\d+)?)\s*([a-zA-Z]+)$", u)
    if m:
        embedded_qty = float(m.group(1))
        unit_part = config.UNIT_SYNONYMS.get(m.group(2).lower(), m.group(2).lower())
        return embedded_qty, unit_part
    return None, config.UNIT_SYNONYMS.get(u, u)


def _extract_weight_from_text(text: str) -> Optional[Tuple[float, str]]:
    """Extract weight/volume from English ranges ('950 - 1050 gm') or Hindi phrases ('आधा किलो')."""
    if not text:
        return None

    # 1. Range in English: e.g., "950 - 1050 gm", "450-550 gm", "480-500 gm"
    range_match = re.search(
        r"(\d+(?:\.\d+)?)\s*(?:-|to)\s*(\d+(?:\.\d+)?)\s*(gm|gms|g|kg|kgs|ml|ltr|l)\b",
        text,
        flags=re.IGNORECASE,
    )
    if range_match:
        low = float(range_match.group(1))
        high = float(range_match.group(2))
        unit = config.UNIT_SYNONYMS.get(range_match.group(3).lower(), range_match.group(3).lower())
        return (low + high) / 2.0, unit

    # 2. Single explicit quantity + unit in text: e.g., "500 gm", "1 pc", "250ml"
    single_match = re.search(
        r"(\d+(?:\.\d+)?)\s*(gm|gms|g|kg|kgs|ml|ltr|l|pc|pcs|piece|pieces|bundle|punnet)\b",
        text,
        flags=re.IGNORECASE,
    )
    if single_match:
        val = float(single_match.group(1))
        unit = config.UNIT_SYNONYMS.get(single_match.group(2).lower(), single_match.group(2).lower())
        return val, unit

    # 3. Hindi weight phrases
    for phrase, (val, unit) in config.HINDI_WEIGHT_PHRASES.items():
        if phrase in text:
            return val, unit

    return None


def extract_pack_attribute(
    qty_raw: Any,
    unit_raw: Any,
    hint_text: str = "",
) -> PackAttribute:
    """Build a normalized PackAttribute from explicit columns and optional text hints."""
    qty_val: Optional[float] = None
    if qty_raw is not None:
        try:
            import pandas as pd
            if not (isinstance(qty_raw, float) and pd.isna(qty_raw)) and str(qty_raw).strip() != "":
                qty_val = float(str(qty_raw).strip())
        except (ValueError, TypeError):
            qty_val = None

    embedded_qty, norm_unit = _canonicalize_unit(_safe_str(unit_raw))
    if embedded_qty is not None and (qty_val is None or qty_val == embedded_qty):
        qty_val = embedded_qty

    hint_parsed = _extract_weight_from_text(hint_text)

    # Special case: Catalogue sometimes sets unit='Piece' while child_product_name specifies
    # exact weight range (e.g., Papaya: child_product_name='950 - 1050 gm', quantity=1, unit='Piece')
    if norm_unit == "piece" and hint_parsed is not None and hint_parsed[1] in {"gm", "kg", "ml", "ltr"}:
        h_val, h_unit = hint_parsed
        family, mult = config.UNIT_BASE_CONVERSION[h_unit]
        return PackAttribute(
            family=family,
            base_value=h_val * mult,
            raw_qty=h_val,
            raw_unit=h_unit,
            display=f"{h_val:g} {h_unit} (via '{hint_text.strip()}')",
        )

    if norm_unit in config.UNIT_BASE_CONVERSION and qty_val is not None:
        family, mult = config.UNIT_BASE_CONVERSION[norm_unit]
        return PackAttribute(
            family=family,
            base_value=qty_val * mult,
            raw_qty=qty_val,
            raw_unit=norm_unit,
            display=f"{qty_val:g} {norm_unit}",
        )

    if hint_parsed is not None:
        h_val, h_unit = hint_parsed
        if h_unit in config.UNIT_BASE_CONVERSION:
            family, mult = config.UNIT_BASE_CONVERSION[h_unit]
            return PackAttribute(
                family=family,
                base_value=h_val * mult,
                raw_qty=h_val,
                raw_unit=h_unit,
                display=f"{h_val:g} {h_unit}",
            )

    return PackAttribute(
        family="unknown",
        base_value=qty_val,
        raw_qty=qty_val,
        raw_unit=norm_unit,
        display=f"{qty_val if qty_val is not None else '?'} {norm_unit}".strip() or "Unknown",
    )


def _broad_category(cat: str, subcat: str = "") -> str:
    # Check specific sub-category first so "Veggies & Fruits / Fruits" resolves to "fruits"
    for text in (subcat, cat):
        t = text.lower().strip()
        if not t or t == "not used":
            continue
        if any(k in t for k in ("drink", "pickle", "ready to eat", "ready to cook", "snack", "festival")):
            return "processed"
        if any(k in t for k in ("dairy", "milk", "paneer", "curd", "ghee")):
            return "dairy"
        if any(k in t for k in ("leafy", "vegetable", "salad")):
            return "vegetables"
        if any(k in t for k in ("fruit", "mango")):
            return "fruits"
        if any(k in t for k in ("rice", "flour", "daal", "dal", "grain", "pulse", "spice", "oil", "sweetener", "millet", "groceries")):
            return "groceries"
        if "veggie" in t:
            return "vegetables"
    return "other"


def _detect_processed_keywords(raw_text: str) -> Set[str]:
    ascii_only = re.sub(r"[^a-zA-Z\s]", " ", raw_text).lower()
    found = set()
    for w in ascii_only.split():
        s = _singularize(w)
        if s in config.PROCESSED_FORM_KEYWORDS or w in config.PROCESSED_FORM_KEYWORDS:
            found.add(s)
    return found


def _evaluate_pack_compatibility(
    farmer_pack: PackAttribute,
    cat_pack: PackAttribute,
) -> Tuple[float, str]:
    """Compare normalized pack attributes and return (score_adjustment, note)."""
    if farmer_pack.family == "unknown" or cat_pack.family == "unknown":
        return 0.0, "Pack attributes incomplete"
    if farmer_pack.base_value is None or cat_pack.base_value is None:
        return 0.0, "Pack quantity missing"
    if farmer_pack.base_value <= 0 or cat_pack.base_value <= 0:
        return 0.0, "Non-positive pack quantity"

    if farmer_pack.family == cat_pack.family:
        f_val = farmer_pack.base_value
        c_val = cat_pack.base_value
        rel_diff = abs(f_val - c_val) / max(f_val, c_val)
        if rel_diff <= config.PACK_SIZE_TOLERANCE_RATIO:
            return config.PACK_SIZE_EXACT_BONUS, f"Exact/compatible pack match ({farmer_pack.display} vs {cat_pack.display})"

        ratio = max(f_val, c_val) / min(f_val, c_val)
        if ratio <= 2.5:
            return -config.PACK_SIZE_MISMATCH_MODERATE_PENALTY, (
                f"Pack size mismatch ({farmer_pack.display} vs {cat_pack.display}, ratio {ratio:.2g}x)"
            )
        return -config.PACK_SIZE_MISMATCH_SEVERE_PENALTY, (
            f"Major pack size mismatch ({farmer_pack.display} vs {cat_pack.display}, ratio {ratio:.2g}x)"
        )

    # Incompatible unit families (e.g., weight vs bundle, count vs volume)
    return -config.PACK_SIZE_MISMATCH_MODERATE_PENALTY, (
        f"Unit family mismatch ({farmer_pack.family}:{farmer_pack.display} vs {cat_pack.family}:{cat_pack.display})"
    )


def score_candidate(
    farmer_clean: str,
    farmer_tokens: List[str],
    farmer_raw: str,
    farmer_cat: str,
    farmer_pack: PackAttribute,
    cat_entry: Dict[str, Any],
) -> CandidateScore:
    """Compute a comprehensive similarity + attribute-validated score for one pair."""
    cat_clean = cat_entry["clean_name"]
    cat_tokens = cat_entry["tokens"]
    cat_aliases = cat_entry["aliases"]
    combined_clean = cat_entry["combined_clean"]
    combined_tokens = cat_entry["combined_tokens"]
    combined_aliases = cat_entry["combined_aliases"]

    if not farmer_clean or not cat_clean:
        return CandidateScore(
            cat_row_idx=cat_entry["row_idx"],
            cat_product_id=cat_entry["product_id"],
            cat_parent_name=cat_entry["parent_name"],
            cat_child_name=cat_entry["child_name"],
            cat_display_name=cat_entry["display_name"],
            cat_pack=cat_entry["pack"],
            token_sort_score=0.0,
            token_set_score=0.0,
            wratio_score=0.0,
            alias_score=0.0,
            base_text_score=0.0,
            attribute_adjustment=0.0,
            final_score=0.0,
            match_method="Empty Text",
            attribute_note="Missing product text",
        )

    token_sort = float(fuzz.token_sort_ratio(farmer_clean, cat_clean))
    token_set = float(fuzz.token_set_ratio(farmer_clean, cat_clean))
    wratio = float(fuzz.WRatio(farmer_clean, cat_clean))

    best_alias_score = 0.0
    for alias in cat_aliases + combined_aliases:
        a_sort = float(fuzz.token_sort_ratio(farmer_clean, alias))
        a_wratio = float(fuzz.WRatio(farmer_clean, alias))
        a_set = float(fuzz.token_set_ratio(farmer_clean, alias))
        a_score = 0.55 * a_sort + 0.25 * a_set + 0.20 * a_wratio
        if a_score > best_alias_score:
            best_alias_score = a_score

    # Also score against parent + child variant combined text (e.g., "Millet Flours | Little")
    comb_sort = float(fuzz.token_sort_ratio(farmer_clean, combined_clean))
    comb_set = float(fuzz.token_set_ratio(farmer_clean, combined_clean))
    comb_wratio = float(fuzz.WRatio(farmer_clean, combined_clean))
    comb_text_score = 0.40 * comb_sort + 0.30 * comb_set + 0.30 * comb_wratio

    # Combine RapidFuzz metrics
    full_text_score = 0.40 * token_sort + 0.30 * token_set + 0.30 * wratio
    if best_alias_score >= max(full_text_score, comb_text_score):
        base_text_score = best_alias_score
        match_method = "RapidFuzz Alias + TokenSet"
    elif comb_text_score > full_text_score:
        base_text_score = comb_text_score
        token_sort = comb_sort
        token_set = comb_set
        wratio = comb_wratio
        match_method = "RapidFuzz Parent+Variant Multi-Metric"
    else:
        base_text_score = full_text_score
        match_method = "RapidFuzz Multi-Metric (Sort/Set/WRatio)"

    if (
        farmer_clean == cat_clean
        or farmer_clean == combined_clean
        or farmer_clean in cat_aliases
        or farmer_clean in combined_aliases
    ):
        match_method = "Exact Normalized + Attribute Match"

    # Distinguishing token coverage guard:
    # Check that each core farmer token is represented in parent+child tokens
    unmatched_tokens: List[str] = []
    for f_tok in farmer_tokens:
        best_tok_sim = max((fuzz.ratio(f_tok, c_tok) for c_tok in combined_tokens), default=0.0)
        if best_tok_sim < 82.0:
            unmatched_tokens.append(f_tok)

    adjustment = 0.0
    notes: List[str] = []

    if unmatched_tokens:
        # Penalize missing distinguishing words (e.g. 'mint' missing in 'bay leaf', 'ooty' missing in 'kanji drink')
        token_penalty = min(45.0, len(unmatched_tokens) * config.MISSING_CORE_TOKEN_PENALTY)
        adjustment -= token_penalty
        notes.append(f"Missing token(s) {unmatched_tokens} (-{token_penalty:.0f})")

    # Processed-form guard (prevent raw produce matching drinks/pickles/powders/flowers)
    farmer_forms = _detect_processed_keywords(farmer_raw)
    cat_forms = _detect_processed_keywords(f"{cat_entry['parent_name']} {cat_entry['child_name']}")
    unexpected_forms = cat_forms - farmer_forms
    # Also check botanical non-fruit parts like 'flower', 'stem' when not requested
    for part_kw in ("flower", "stem"):
        if part_kw in combined_tokens and part_kw not in farmer_tokens:
            unexpected_forms.add(part_kw)
    if unexpected_forms:
        adjustment -= config.PROCESSED_FORM_MISMATCH_PENALTY
        notes.append(f"Product form mismatch {sorted(unexpected_forms)} (-{config.PROCESSED_FORM_MISMATCH_PENALTY:.0f})")

    # Pack size / unit attribute validation
    pack_adj, pack_note = _evaluate_pack_compatibility(farmer_pack, cat_entry["pack"])
    adjustment += pack_adj
    notes.append(pack_note)

    # Category compatibility check
    f_broad = _broad_category(farmer_cat)
    c_broad = _broad_category(cat_entry["category"], cat_entry["sub_category"])
    if f_broad != "other" and c_broad != "other":
        if f_broad == c_broad:
            adjustment += config.CATEGORY_MATCH_BONUS
        elif {f_broad, c_broad} == {"vegetables", "fruits"}:
            # Some items like Raw Banana / Papaya straddle Produce sub-cats; minor neutral
            pass
        elif c_broad == "processed" and f_broad in {"vegetables", "fruits"}:
            adjustment -= config.CATEGORY_MISMATCH_PENALTY
            notes.append(f"Category mismatch ({f_broad} vs {c_broad})")
        elif f_broad != c_broad:
            adjustment -= config.CATEGORY_MISMATCH_PENALTY * 0.5
            notes.append(f"Category difference ({f_broad} vs {c_broad})")

    # Distinguish standard catalogue store vs Tvarit Express store when Farmer Extract specifies a non-Tvarit category
    is_tvarit_cat = "tvarit" in cat_entry["category"].lower() or "tvarit" in cat_entry["sub_category"].lower()
    tvarit_penalty = 0.0
    if farmer_cat and "tvarit" not in farmer_cat.lower() and is_tvarit_cat:
        tvarit_penalty = 6.0
        notes.append("Tvarit express variant de-prioritized for standard category")
    elif farmer_cat and cat_entry["category"].strip().lower() == "not used" and c_broad == "other":
        tvarit_penalty = 2.0

    raw_final = min(100.0, base_text_score + adjustment) - tvarit_penalty
    final_score = round(max(0.0, min(100.0, raw_final)), 2)

    return CandidateScore(
        cat_row_idx=cat_entry["row_idx"],
        cat_product_id=cat_entry["product_id"],
        cat_parent_name=cat_entry["parent_name"],
        cat_child_name=cat_entry["child_name"],
        cat_display_name=cat_entry["display_name"],
        cat_pack=cat_entry["pack"],
        token_sort_score=round(token_sort, 2),
        token_set_score=round(token_set, 2),
        wratio_score=round(wratio, 2),
        alias_score=round(best_alias_score, 2),
        base_text_score=round(base_text_score, 2),
        attribute_adjustment=round(adjustment, 2),
        final_score=final_score,
        match_method=match_method,
        attribute_note="; ".join(notes),
        unmatched_tokens=unmatched_tokens,
    )


def _prepare_catalogue_index(catalogue: LoadedDataset) -> List[Dict[str, Any]]:
    """Pre-compute normalized names, variant tokens, and pack attributes for all catalogue rows."""
    df = catalogue.df
    cmap = catalogue.col_map
    entries: List[Dict[str, Any]] = []

    for idx, row in df.iterrows():
        parent_name = _safe_str(row[cmap["parent_product_name"]])
        child_name = _safe_str(row[cmap["child_product_name"]]) if "child_product_name" in cmap else ""
        pid = _safe_str(row[cmap["product_id"]]) if "product_id" in cmap else str(idx)
        qty_raw = row[cmap["quantity"]] if "quantity" in cmap else None
        unit_raw = row[cmap["unit"]] if "unit" in cmap else ""
        category = _safe_str(row[cmap["category"]]) if "category" in cmap else ""
        sub_category = _safe_str(row[cmap["sub_category"]]) if "sub_category" in cmap else ""

        clean_name, tokens, aliases = normalize_product_text(parent_name)
        child_variant_tokens = _extract_child_variant_tokens(child_name)
        combined_tokens = list(tokens)
        for ct in child_variant_tokens:
            if ct not in combined_tokens:
                combined_tokens.append(ct)
        combined_clean = " ".join(combined_tokens)

        combined_aliases: List[str] = []
        if child_variant_tokens:
            for al in aliases:
                al_toks = al.split()
                merged = al_toks + [ct for ct in child_variant_tokens if ct not in al_toks]
                ca = " ".join(merged).strip()
                if ca and ca not in combined_aliases:
                    combined_aliases.append(ca)

        pack = extract_pack_attribute(qty_raw, unit_raw, hint_text=child_name)

        display_name = parent_name
        if child_name and child_name != "-":
            display_name = f"{parent_name} | {child_name}"

        entries.append({
            "row_idx": idx,
            "product_id": pid,
            "parent_name": parent_name,
            "child_name": child_name,
            "display_name": display_name,
            "clean_name": clean_name,
            "tokens": tokens,
            "aliases": aliases,
            "child_variant_tokens": child_variant_tokens,
            "combined_tokens": combined_tokens,
            "combined_clean": combined_clean,
            "combined_aliases": combined_aliases,
            "pack": pack,
            "category": category,
            "sub_category": sub_category,
        })

    return entries


def match_products(
    catalogue: LoadedDataset,
    farmer: LoadedDataset,
    validation: ValidationResult,
    high_threshold: float = config.HIGH_CONFIDENCE_THRESHOLD,
    medium_threshold: float = config.MEDIUM_CONFIDENCE_THRESHOLD,
    ambiguity_margin: float = config.AMBIGUITY_MARGIN,
) -> List[MatchDecision]:
    """
    Match every Farmer Extract record against the Product Catalogue with
    confidence classification, attribute validation, and ambiguity detection.
    """
    cat_index = _prepare_catalogue_index(catalogue)
    df_farmer = farmer.df
    fmap = farmer.col_map

    decisions: List[MatchDecision] = []

    for idx, row in df_farmer.iterrows():
        farmer_name = _safe_str(row[fmap["product_name"]])
        farmer_cat = _safe_str(row[fmap["category"]]) if "category" in fmap else ""
        unit_raw = row[fmap["unit"]] if "unit" in fmap else ""
        parsed = validation.parsed_farmer.get(idx, {})
        pack_size_val = parsed.get("pack_size")
        sale_price = parsed.get("sale_price")
        mrp = parsed.get("mrp")
        delivered_qty = parsed.get("delivered_qty")

        farmer_pack = extract_pack_attribute(pack_size_val, unit_raw, hint_text=farmer_name)
        farmer_clean, farmer_tokens, _ = normalize_product_text(farmer_name)

        if not farmer_name:
            decisions.append(MatchDecision(
                farmer_row_idx=idx,
                farmer_product_name="<MISSING>",
                farmer_category=farmer_cat,
                farmer_pack=farmer_pack,
                farmer_sale_price=sale_price,
                farmer_mrp=mrp,
                farmer_delivered_qty=delivered_qty,
                status="MANUAL_REVIEW",
                best_candidate=None,
                second_best_candidate=None,
                reason="Missing product name in Farmer Extract; excluded from auto-update.",
            ))
            continue

        scored: List[CandidateScore] = [
            score_candidate(
                farmer_clean=farmer_clean,
                farmer_tokens=farmer_tokens,
                farmer_raw=farmer_name,
                farmer_cat=farmer_cat,
                farmer_pack=farmer_pack,
                cat_entry=cat_entry,
            )
            for cat_entry in cat_index
        ]
        scored.sort(key=lambda c: c.final_score, reverse=True)

        best = scored[0] if scored else None
        second_best = scored[1] if len(scored) > 1 else None

        # Determine classification
        if idx in validation.unsafe_farmer_rows:
            reason = (
                "Conflicting/duplicate Farmer Extract entry; requires manual verification."
                if idx in validation.conflicting_farmer_rows
                else "Farmer Extract record has missing/invalid price or quantity data; unsafe for automatic update."
            )
            status = "MANUAL_REVIEW"
        elif best is None or best.final_score < medium_threshold:
            status = "UNMATCHED"
            if best is None:
                reason = "No catalogue candidates available."
            elif best.unmatched_tokens:
                reason = (
                    f"No matching product in catalogue (best score {best.final_score:.1f} < {medium_threshold:.0f}; "
                    f"distinguishing token(s) {best.unmatched_tokens} absent in '{best.cat_parent_name}')."
                )
            else:
                reason = (
                    f"Confidence score {best.final_score:.1f} below threshold {medium_threshold:.0f} "
                    f"({best.attribute_note})."
                )
        elif best.final_score < high_threshold:
            status = "MANUAL_REVIEW"
            reason = (
                f"Medium confidence score ({best.final_score:.1f} in {medium_threshold:.0f}-{high_threshold-0.01:.2f}): "
                f"{best.attribute_note}."
            )
        else:
            # High confidence (>= 95): check ambiguity and catalogue row safety
            is_ambiguous = (
                second_best is not None
                and second_best.final_score >= (medium_threshold - 5.0)
                and (best.final_score - second_best.final_score) < ambiguity_margin
            )
            if is_ambiguous and second_best is not None:
                status = "MANUAL_REVIEW"
                reason = (
                    f"Ambiguous match: top candidate '{best.cat_display_name}' ({best.final_score:.1f}) and "
                    f"second-best '{second_best.cat_display_name}' ({second_best.final_score:.1f}) "
                    f"differ by less than {ambiguity_margin:.1f} points."
                )
            elif best.cat_row_idx in validation.unsafe_catalogue_rows:
                status = "MANUAL_REVIEW"
                reason = (
                    f"Matched '{best.cat_display_name}' ({best.final_score:.1f}), but target catalogue row "
                    f"has missing/invalid price or stock data."
                )
            else:
                status = "AUTO_MATCH"
                reason = f"High confidence automatic match ({best.final_score:.1f}): {best.attribute_note}."

        decisions.append(MatchDecision(
            farmer_row_idx=idx,
            farmer_product_name=farmer_name,
            farmer_category=farmer_cat,
            farmer_pack=farmer_pack,
            farmer_sale_price=sale_price,
            farmer_mrp=mrp,
            farmer_delivered_qty=delivered_qty,
            status=status,
            best_candidate=best,
            second_best_candidate=second_best,
            reason=reason,
        ))

    # Cross-row collision detection: never let two AUTO_MATCH rows update the same catalogue SKU
    target_map: Dict[int, List[MatchDecision]] = {}
    for dec in decisions:
        if dec.status == "AUTO_MATCH" and dec.best_candidate is not None:
            target_map.setdefault(dec.best_candidate.cat_row_idx, []).append(dec)

    for cat_idx, collided in target_map.items():
        if len(collided) > 1:
            names = [d.farmer_product_name for d in collided]
            for dec in collided:
                dec.status = "MANUAL_REVIEW"
                dec.reason = (
                    f"Multiple Farmer Extract records ({names}) matched the same catalogue row "
                    f"'{dec.best_candidate.cat_display_name}'; flagged to prevent unsafe double update."
                )
            logger.warning("Collision detected on catalogue row %d for farmer items %s", cat_idx, names)

    auto_cnt = sum(1 for d in decisions if d.status == "AUTO_MATCH")
    rev_cnt = sum(1 for d in decisions if d.status == "MANUAL_REVIEW")
    unm_cnt = sum(1 for d in decisions if d.status == "UNMATCHED")
    logger.info(
        "Matching complete: %d AUTO_MATCH, %d MANUAL_REVIEW, %d UNMATCHED (total %d).",
        auto_cnt, rev_cnt, unm_cnt, len(decisions),
    )
    return decisions
