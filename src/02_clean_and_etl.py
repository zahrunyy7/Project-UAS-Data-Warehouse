"""Data Cleaning, Processing, and Star Schema ETL Pipeline for Specialty Coffee.

Reads data/raw/dataset_raw.csv (CoffeeReview.com scrape), performs profiling,
deduplication, multi-currency & multi-unit price normalization to USD per 100g,
origin/brew/flavor classification, and loads Kimball Star Schema CSVs + SQLite DW.
"""

from __future__ import annotations

import datetime as dt
import html
import json
import logging
import re
import sqlite3
from pathlib import Path
from typing import Any

import pandas as pd

BASE_DIR = Path(__file__).resolve().parent.parent
RAW_PATH = BASE_DIR / "data" / "raw" / "dataset_raw.csv"
PROCESSED_DIR = BASE_DIR / "data" / "processed"
WAREHOUSE_DIR = BASE_DIR / "data" / "warehouse"
SCHEMA_SQL_PATH = BASE_DIR / "sql" / "schema.sql"
SQLITE_PATH = WAREHOUSE_DIR / "dw_specialty_coffee.sqlite"

# Standardized FX rates to USD (Dec 2026 reference)
FX_TO_USD = {
    "USD": 1.000,
    "TWD": 0.031,   # NT $
    "CZK": 0.042,   # Kč
    "GBP": 1.270,   # £
    "EUR": 1.080,   # €
    "SGD": 0.745,   # SGD $
    "AUD": 0.650,   # AU$
    "HKD": 0.128,   # HK $
    "CAD": 0.720,   # CA$
}

ORIGIN_RULES: list[tuple[str, str, str, int, list[str]]] = [
    ("ethiopia", "Ethiopia", "Africa", 1, ["ethiopia", "sidamo", "sidama", "yirgacheffe", "guji", "hambela", "gedeb", "worka", "uraga", "limu", "harar", "bench maji", "shakiso", "bensa", "kaffa"]),
    ("colombia", "Colombia", "Latin America", 1, ["colombia", "huila", "antioquia", "cauca", "tolima", "narino", "nariño", "quindio", "caldas", "risaralda", "el paraiso", "monteblanco", "faiber bolanos", "finca"]),
    ("kenya", "Kenya", "Africa", 1, ["kenya", "kirinyaga", "nyeri", "murang'a", "kiambu", "embu", "karimikui", "gatomboya", "kagumo", "ndiani"]),
    ("costa_rica", "Costa Rica", "Latin America", 1, ["costa rica", "tarrazu", "tarrazú", "alajuela", "central valley", "west valley", "brunca", "chirripo"]),
    ("guatemala", "Guatemala", "Latin America", 1, ["guatemala", "antigua", "huehuetenango", "acatenango", "atitlan", "atitlán", "fraijanes", "coban", "bella carmona"]),
    ("panama", "Panama", "Latin America", 1, ["panama", "boquete", "volcan", "volcán", "esmeralda", "hartmann", "janson", "elida", "altieri"]),
    ("ecuador", "Ecuador", "Latin America", 1, ["ecuador", "loja", "pichincha", "imbabura", "soledad", "fabian lomas"]),
    ("el_salvador", "El Salvador", "Latin America", 1, ["el salvador", "santa ana", "chalatenango", "ilamatepec", "pacamara"]),
    ("peru", "Peru", "Latin America", 1, ["peru", "perú", "cajamarca", "cusco", "amazonas", "chirinos"]),
    ("honduras", "Honduras", "Latin America", 1, ["honduras", "marcala", "copan", "copán", "santa barbara", "el paraiso honduras"]),
    ("nicaragua", "Nicaragua", "Latin America", 1, ["nicaragua", "jinotega", "matagalpa", "nueva segovia"]),
    ("mexico", "Mexico", "Latin America", 1, ["mexico", "méxico", "chiapas", "oaxaca", "veracruz"]),
    ("brazil", "Brazil", "Latin America", 1, ["brazil", "brasil", "sul de minas", "cerrado", "mogiana"]),
    ("california_usa", "California (USA)", "North America & Pacific", 1, ["california", "frinj"]),
    ("hawaii_usa", "Hawaii (USA)", "North America & Pacific", 1, ["hawaii", "hawai'i", "hawai’i", "kona", "kaʻū", "ka‘ū", "ka'u", "kau", "maui", "oahu", "puna"]),
    ("indonesia", "Indonesia", "Asia-Pacific", 1, ["indonesia", "sumatra", "java", "aceh", "gayo", "toraja", "bali", "kintamani", "lintong", "flores", "papua", "mandheling", "kerinci"]),
    ("taiwan", "Taiwan", "Asia-Pacific", 1, ["taiwan", "alishan", "alisan", "nantou", "chiayi", "yunlin", "23°n", "23n"]),
    ("rwanda_burundi", "Rwanda & Burundi", "Africa", 1, ["rwanda", "burundi", "nyamasheke", "kivu", "kayanza", "rwumba"]),
    ("papua_new_guinea", "Papua New Guinea", "Asia-Pacific", 1, ["papua new guinea", "png", "kindeng", "waghi", "sigri"]),
    ("yemen", "Yemen", "Middle East & Africa", 1, ["yemen", "mocha", "haraz"]),
    ("india_asia_other", "Asia Other (India/Thailand/China)", "Asia-Pacific", 1, ["india", "monsooned malabar", "thailand", "chiang mai", "china", "yunnan", "laos", "vietnam", "myanmar"]),
    ("tanzania_uganda", "Tanzania & Uganda", "Africa", 1, ["tanzania", "uganda", "kilimanjaro", "mbeya", "rwenzori"]),
    ("jamaica_bolivia", "Other Americas (Bolivia/Jamaica)", "Latin America", 1, ["bolivia", "caranavi", "jamaica", "blue mountain"]),
]

FLAVOR_RULES: list[tuple[str, list[str]]] = [
    ("Floral & Tea-Like", ["jasmine", "honeysuckle", "lavender", "rose", "blossom", "bergamot", "hibiscus", "magnolia", "chamomile", "tea", "orchid", "freesia", "gardenia", "floral"]),
    ("Fruity & Berry", ["blueberry", "raspberry", "blackberry", "strawberry", "cherry", "plum", "apricot", "peach", "nectarine", "mango", "passion fruit", "lychee", "pomegranate", "currant", "grape", "fig", "apple", "pear", "pineapple", "guava", "papaya", "berry", "fruit"]),
    ("Citrus & Bright", ["lemon", "lime", "orange", "mandarin", "tangerine", "grapefruit", "pomelo", "yuzu", "citrus", "zest", "marmalade"]),
    ("Chocolate & Nutty", ["dark chocolate", "milk chocolate", "baking chocolate", "cocoa", "cacao", "fudge", "almond", "hazelnut", "walnut", "pecan", "pistachio", "peanut", "cashew", "praline", "nougat", "marzipan", "nut"]),
    ("Sweet & Caramel", ["caramel", "toffee", "butterscotch", "brown sugar", "molasses", "honey", "maple", "vanilla", "cane sugar", "marshmallow", "butter", "cream"]),
    ("Spiced & Earthy", ["clove", "cinnamon", "cardamom", "nutmeg", "ginger", "peppercorn", "cedar", "sandalwood", "tobacco", "herbal", "savory", "pine", "spice"]),
]

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
)
logger = logging.getLogger(__name__)


def clean_text(value: Any) -> str:
    """Normalize whitespace and decode HTML entities."""
    if value is None:
        return ""
    text = html.unescape(str(value))
    return re.sub(r"\s+", " ", text).strip()


def parse_review_month(date_raw: str) -> tuple[int | None, str | None, int | None, int | None, str | None, str | None, str | None]:
    """Parse 'Dec 2026' into (date_key, year_month, year, quarter, month_num, month_name, season_label)."""
    txt = clean_text(date_raw)
    if not txt:
        return None, None, None, None, None, None, None
    try:
        parsed = dt.datetime.strptime(txt, "%b %Y")
    except ValueError:
        try:
            parsed = dt.datetime.strptime(txt, "%B %Y")
        except ValueError:
            return None, None, None, None, None, None, None

    year = parsed.year
    month_num = parsed.month
    date_key = int(f"{year}{month_num:02d}01")
    year_month = f"{year}-{month_num:02d}"
    q_num = (month_num - 1) // 3 + 1
    quarter = f"Q{q_num}"
    month_name = parsed.strftime("%B")
    season_map = {
        1: "Q1 (Jan-Mar)",
        2: "Q2 (Apr-Jun)",
        3: "Q3 (Jul-Sep)",
        4: "Q4 (Oct-Dec)",
    }
    return date_key, year_month, year, quarter, month_num, month_name, season_map[q_num]


def classify_origin(coffee_name: str, assessment: str) -> tuple[str, str, str, int]:
    """Extract coffee origin country and macro-region from title and review notes."""
    title_low = clean_text(coffee_name).lower()
    text_low = f"{title_low} {clean_text(assessment).lower()}"

    # Check blend first if explicit blend wording in title
    if any(k in title_low for k in ["blend", "espresso signature", "christmas", "holiday", "good tidings", "the remedy", "winter", "velvet", "house"]):
        if "blend" in title_low or not any(kw in title_low for _, _, _, _, kws in ORIGIN_RULES for kw in kws):
            return "blend_multi", "Blend / Multi-Origin", "Multi-Origin / Blend", 0

    # Check California before Colombia ('finca' appears in California Santa Barbara Geisha - Finca 1890)
    if "california" in title_low or "frinj" in title_low:
        return "california_usa", "California (USA)", "North America & Pacific", 1

    for origin_nk, country, region, is_so, keywords in ORIGIN_RULES:
        for kw in keywords:
            if re.search(rf"\b{re.escape(kw)}\b", title_low):
                return origin_nk, country, region, is_so

    # Fallback check inside assessment text
    for origin_nk, country, region, is_so, keywords in ORIGIN_RULES:
        for kw in keywords:
            if re.search(rf"\b{re.escape(kw)}\b", text_low):
                return origin_nk, country, region, is_so

    if "blend" in text_low:
        return "blend_multi", "Blend / Multi-Origin", "Multi-Origin / Blend", 0

    return "unspecified_blend", "Blend / Unspecified Origin", "Multi-Origin / Unspecified", 0


def classify_brew_category(coffee_name: str, price_raw: str, assessment: str) -> str:
    """Classify brew style or product format."""
    combined = f"{clean_text(coffee_name)} {clean_text(price_raw)} {clean_text(assessment)}".lower()
    if any(k in combined for k in ["capsule", "capsules", "pod", "pods", "nespresso", "keurig"]):
        return "Capsule / Pod"
    if "decaf" in combined or "decaffeinated" in combined:
        return "Decaf"
    if "evaluated as espresso" in combined or "espresso" in clean_text(coffee_name).lower():
        return "Espresso"
    if any(k in combined for k in ["cold brew", "ready-to-drink", "rtd", "concentrate"]):
        return "Cold Brew / RTD"
    return "Filter / Pour-Over"


def classify_flavor_family(assessment: str) -> str:
    """Determine dominant flavor family from Blind Assessment descriptors."""
    low = clean_text(assessment).lower()
    scores: dict[str, int] = {}
    for family, keywords in FLAVOR_RULES:
        hits = sum(1 for kw in keywords if kw in low)
        if hits > 0:
            scores[family] = hits
    if not scores:
        return "Balanced / Other"
    # Return highest matching family
    return max(scores.items(), key=lambda kv: kv[1])[0]


def assign_rating_tier(rating: int) -> str:
    """Categorize 100-point coffee rating score into industry tiers."""
    if rating >= 95:
        return "Exceptional (95+)"
    if rating >= 93:
        return "Outstanding (93-94)"
    if rating >= 90:
        return "Very Good (90-92)"
    return "Good (<90)"


def detect_currency_and_amount(price_part: str) -> tuple[str | None, float | None]:
    """Parse currency code and numeric price from left side of price string."""
    s = clean_text(price_part)
    up = s.upper()
    if "NT" in up or "TWD" in up:
        curr = "TWD"
    elif "SGD" in up:
        curr = "SGD"
    elif "AU$" in up or "AUD" in up:
        curr = "AUD"
    elif "HK" in up:
        curr = "HKD"
    elif "KČ" in up or "Kč" in s or "CZK" in up:
        curr = "CZK"
    elif "CA$" in up or "CAD" in up:
        curr = "CAD"
    elif "£" in s or "GBP" in up:
        curr = "GBP"
    elif "€" in s or "EUR" in up:
        curr = "EUR"
    elif "$" in s or "USD" in up:
        curr = "USD"
    else:
        return None, None

    num_m = re.search(r"(\d[\d,]*(?:\.\d+)?)", s)
    if not num_m:
        return None, None
    try:
        amount = float(num_m.group(1).replace(",", ""))
    except ValueError:
        return None, None
    if amount <= 0:
        return None, None
    return curr, amount


def parse_weight_grams(unit_part: str) -> float | None:
    """Parse packaging weight into standardized grams (handles oz, g, kg, lb; skips capsules/pods)."""
    s = clean_text(unit_part).lower()
    if any(k in s for k in ["capsule", "pod", "packet", "sachet", "stick", "bottle", "can"]):
        # Look only if explicit gram/ounce weight precedes bundle text, e.g. '100 grams (bundled...)'
        if not re.match(r"^\d+(?:\.\d+)?\s*(?:grams|gram|g|ounces|ounce|oz|kg|pounds|pound|lb)\b", s):
            return None

    m = re.match(r"(\d+(?:\.\d+)?)\s*(grams|gram|g|ounces|ounce|oz|kilograms|kilogram|kg|pounds|pound|lb)\b", s)
    if not m:
        return None
    val = float(m.group(1))
    unit = m.group(2)
    if val <= 0:
        return None
    if unit in {"grams", "gram", "g"}:
        return round(val, 2)
    if unit in {"ounces", "ounce", "oz"}:
        return round(val * 28.3495, 2)
    if unit in {"kilograms", "kilogram", "kg"}:
        return round(val * 1000.0, 2)
    if unit in {"pounds", "pound", "lb"}:
        return round(val * 453.592, 2)
    return None


def normalize_price_to_usd_100g(price_raw: str) -> tuple[float | None, float | None, float | None, int]:
    """Return (pack_price_usd, pack_weight_grams, price_per_100g_usd, has_price_flag)."""
    txt = clean_text(price_raw)
    if not txt or "/" not in txt:
        return None, None, None, 0

    # Fix source typo like '$70/00/4 ounces' -> '$70.00/4 ounces'
    txt = re.sub(r"^(\$\d+)/(\d{2})/", r"\1.\2/", txt)
    price_part, unit_part = txt.split("/", 1)
    curr, raw_amt = detect_currency_and_amount(price_part)
    grams = parse_weight_grams(unit_part)
    if curr is None or raw_amt is None or grams is None or grams <= 0:
        return None, None, None, 0

    fx = FX_TO_USD.get(curr, 1.0)
    pack_usd = round(raw_amt * fx, 2)
    per_100g_usd = round((pack_usd / grams) * 100.0, 2)

    # Guardrail for extreme invalid prices
    if pack_usd <= 0 or per_100g_usd <= 0.5 or per_100g_usd > 500.0:
        return None, None, None, 0

    return pack_usd, grams, per_100g_usd, 1


def assign_price_tier(price_per_100g: float | None, has_price_flag: int) -> tuple[str, int]:
    """Assign ordered price tier based on USD per 100g."""
    if has_price_flag == 0 or price_per_100g is None or pd.isna(price_per_100g):
        return "Not Specified", 0
    if price_per_100g < 5.0:
        return "Value (<$5/100g)", 1
    if price_per_100g < 10.0:
        return "Mid-Premium ($5-$10/100g)", 2
    if price_per_100g < 20.0:
        return "High-End ($10-$20/100g)", 3
    return "Ultra-Reserve ($20+/100g)", 4


def assign_roaster_tier(cnt: int) -> str:
    """Categorize roaster review volume."""
    if cnt >= 10:
        return "High-Volume (10+)"
    if cnt >= 5:
        return "Active (5-9)"
    if cnt >= 2:
        return "Moderate (2-4)"
    return "Single Review (1)"


def main() -> None:
    """Execute CoffeeReview cleaning, Star Schema build, and SQLite load."""
    if not RAW_PATH.exists():
        raise FileNotFoundError(f"Raw coffee dataset not found at {RAW_PATH}")

    PROCESSED_DIR.mkdir(parents=True, exist_ok=True)
    WAREHOUSE_DIR.mkdir(parents=True, exist_ok=True)

    df_raw = pd.read_csv(RAW_PATH, dtype=str, keep_default_na=False)
    raw_count = len(df_raw)
    logger.info("Loaded %d raw coffee review records from %s", raw_count, RAW_PATH)

    raw_profile = {
        "raw_total_rows": int(raw_count),
        "raw_non_usd_prices": int(
            sum(
                1 for p in df_raw["price_raw"]
                if clean_text(p) and not clean_text(p).startswith("$")
            )
        ),
        "raw_capsule_or_pod_prices": int(
            sum(1 for p in df_raw["price_raw"] if re.search(r"capsule|pod", p, re.I))
        ),
        "raw_ounce_units": int(sum(1 for p in df_raw["price_raw"] if "ounce" in p.lower())),
        "raw_gram_units": int(sum(1 for p in df_raw["price_raw"] if "gram" in p.lower())),
        "raw_unique_price_formats": int(df_raw["price_raw"].nunique()),
    }

    df = df_raw.copy()
    df["review_slug_nk"] = df["review_slug"].map(clean_text)
    df["roaster_name_clean"] = df["roaster_name_raw"].map(clean_text)
    df["coffee_name_clean"] = df["coffee_name_raw"].map(clean_text)
    df["blind_assessment_clean"] = df["blind_assessment_raw"].map(clean_text)
    df["rating_score"] = pd.to_numeric(df["rating_raw"], errors="coerce")

    date_parsed = [parse_review_month(v) for v in df["review_date_raw"]]
    df["date_key"] = [d[0] for d in date_parsed]
    df["year_month"] = [d[1] for d in date_parsed]
    df["year"] = [d[2] for d in date_parsed]
    df["quarter"] = [d[3] for d in date_parsed]
    df["month_num"] = [d[4] for d in date_parsed]
    df["month_name"] = [d[5] for d in date_parsed]
    df["season_label"] = [d[6] for d in date_parsed]

    rejected_frames: list[pd.DataFrame] = []

    # 1. Core validation
    invalid_mask = (
        (df["review_slug_nk"] == "")
        | (df["roaster_name_clean"] == "")
        | (df["coffee_name_clean"] == "")
        | (df["rating_score"].isna())
        | (df["date_key"].isna())
    )
    if invalid_mask.any():
        rej = df.loc[invalid_mask, ["review_slug", "roaster_name_raw", "coffee_name_raw", "review_date_raw", "rating_raw"]].copy()
        rej["reject_reason"] = "Missing required field or invalid rating/date"
        rejected_frames.append(rej)
        df = df.loc[~invalid_mask].copy()

    df["rating_score"] = df["rating_score"].astype(int)
    df["date_key"] = df["date_key"].astype(int)
    df["year"] = df["year"].astype(int)
    df["month_num"] = df["month_num"].astype(int)

    # 2. Deduplicate by review_slug_nk (keep latest date_key)
    df = df.sort_values(by=["date_key", "source_page"], ascending=[False, True])
    dup_slug = df.duplicated(subset=["review_slug_nk"], keep="first")
    if dup_slug.any():
        rej = df.loc[dup_slug, ["review_slug", "roaster_name_raw", "coffee_name_raw", "review_date_raw", "rating_raw"]].copy()
        rej["reject_reason"] = "Duplicate review_slug_nk (kept latest)"
        rejected_frames.append(rej)
        df = df.loc[~dup_slug].copy()

    # 3. Deduplicate by normalized (roaster_name + coffee_name) -> keep latest review
    df["roaster_nk"] = df["roaster_name_clean"].str.lower()
    df["coffee_norm"] = df["coffee_name_clean"].str.lower()
    dup_rc = df.duplicated(subset=["roaster_nk", "coffee_norm"], keep="first")
    if dup_rc.any():
        rej = df.loc[dup_rc, ["review_slug", "roaster_name_raw", "coffee_name_raw", "review_date_raw", "rating_raw"]].copy()
        rej["reject_reason"] = "Duplicate (roaster_name + coffee_name) - kept latest"
        rejected_frames.append(rej)
        df = df.loc[~dup_rc].copy()

    df = df.reset_index(drop=True)
    clean_count = len(df)
    logger.info("Retained %d clean unique coffee reviews.", clean_count)

    # Quarantine CSV
    if rejected_frames:
        df_rejected = pd.concat(rejected_frames, ignore_index=True)
    else:
        df_rejected = pd.DataFrame(
            columns=["review_slug", "roaster_name_raw", "coffee_name_raw", "review_date_raw", "rating_raw", "reject_reason"]
        )
    df_rejected.to_csv(PROCESSED_DIR / "rejected_rows.csv", index=False, encoding="utf-8-sig")

    # Feature & Business Normalizations
    price_parsed = [normalize_price_to_usd_100g(p) for p in df["price_raw"]]
    df["pack_price_usd"] = [p[0] for p in price_parsed]
    df["pack_weight_grams"] = [p[1] for p in price_parsed]
    df["price_per_100g_usd"] = [p[2] for p in price_parsed]
    df["has_price_flag"] = [p[3] for p in price_parsed]

    origin_parsed = [
        classify_origin(r["coffee_name_clean"], r["blind_assessment_clean"])
        for _, r in df.iterrows()
    ]
    df["origin_nk"] = [o[0] for o in origin_parsed]
    df["origin_country"] = [o[1] for o in origin_parsed]
    df["origin_region"] = [o[2] for o in origin_parsed]
    df["is_single_origin_flag"] = [int(o[3]) for o in origin_parsed]

    df["brew_category"] = [
        classify_brew_category(r["coffee_name_clean"], r["price_raw"], r["blind_assessment_clean"])
        for _, r in df.iterrows()
    ]
    df["flavor_family"] = df["blind_assessment_clean"].map(classify_flavor_family)
    df["rating_tier"] = df["rating_score"].map(assign_rating_tier)
    tier_parsed = [
        assign_price_tier(r["price_per_100g_usd"], int(r["has_price_flag"]))
        for _, r in df.iterrows()
    ]
    df["price_tier"] = [t[0] for t in tier_parsed]
    df["price_tier_order"] = [int(t[1]) for t in tier_parsed]

    df["descriptor_word_count"] = df["blind_assessment_clean"].map(
        lambda s: len(s.split()) if s else 0
    )

    roaster_counts = df["roaster_nk"].value_counts().to_dict()
    df["roaster_activity_tier"] = df["roaster_nk"].map(lambda k: assign_roaster_tier(roaster_counts[k]))

    # Save cleaned dataset
    cleaned_cols = [
        "review_slug_nk",
        "review_url",
        "coffee_name_clean",
        "roaster_name_clean",
        "roaster_activity_tier",
        "origin_country",
        "origin_region",
        "is_single_origin_flag",
        "brew_category",
        "flavor_family",
        "rating_score",
        "rating_tier",
        "year_month",
        "date_key",
        "price_raw",
        "has_price_flag",
        "pack_price_usd",
        "pack_weight_grams",
        "price_per_100g_usd",
        "price_tier",
        "price_tier_order",
        "descriptor_word_count",
        "blind_assessment_clean",
    ]
    df_cleaned = df[cleaned_cols].rename(
        columns={
            "coffee_name_clean": "coffee_name",
            "roaster_name_clean": "roaster_name",
            "blind_assessment_clean": "blind_assessment",
        }
    )
    df_cleaned.to_csv(PROCESSED_DIR / "dataset_cleaned.csv", index=False, encoding="utf-8-sig")

    # =========================================================================
    # Build Star Schema Tables
    # =========================================================================
    dim_date = (
        df[["date_key", "year_month", "year", "quarter", "month_num", "month_name", "season_label"]]
        .drop_duplicates(subset=["date_key"])
        .sort_values("date_key")
        .reset_index(drop=True)
    )

    dim_roaster = (
        df[["roaster_nk", "roaster_name_clean", "roaster_activity_tier"]]
        .drop_duplicates(subset=["roaster_nk"])
        .rename(columns={"roaster_name_clean": "roaster_name"})
        .sort_values("roaster_nk")
        .reset_index(drop=True)
    )
    dim_roaster.insert(0, "roaster_key", range(1, len(dim_roaster) + 1))

    dim_origin = (
        df[["origin_nk", "origin_country", "origin_region", "is_single_origin_flag"]]
        .drop_duplicates(subset=["origin_nk"])
        .sort_values("origin_nk")
        .reset_index(drop=True)
    )
    dim_origin.insert(0, "origin_key", range(1, len(dim_origin) + 1))

    dim_coffee_profile = (
        df[["brew_category", "flavor_family", "rating_tier", "price_tier", "price_tier_order"]]
        .drop_duplicates(subset=["brew_category", "flavor_family", "rating_tier", "price_tier"])
        .sort_values(["brew_category", "flavor_family", "rating_tier", "price_tier_order"])
        .reset_index(drop=True)
    )
    dim_coffee_profile.insert(0, "coffee_profile_key", range(1, len(dim_coffee_profile) + 1))

    df_fact = df.merge(dim_roaster[["roaster_key", "roaster_nk"]], on="roaster_nk", how="left")
    df_fact = df_fact.merge(dim_origin[["origin_key", "origin_nk"]], on="origin_nk", how="left")
    df_fact = df_fact.merge(
        dim_coffee_profile[["coffee_profile_key", "brew_category", "flavor_family", "rating_tier", "price_tier"]],
        on=["brew_category", "flavor_family", "rating_tier", "price_tier"],
        how="left",
    )
    df_fact["review_count"] = 1
    df_fact = df_fact.sort_values(["date_key", "review_slug_nk"]).reset_index(drop=True)
    df_fact.insert(0, "review_fact_id", range(1, len(df_fact) + 1))

    fact_cols = [
        "review_fact_id",
        "review_slug_nk",
        "date_key",
        "roaster_key",
        "origin_key",
        "coffee_profile_key",
        "review_count",
        "has_price_flag",
        "descriptor_word_count",
        "rating_score",
        "pack_price_usd",
        "pack_weight_grams",
        "price_per_100g_usd",
    ]
    fact_coffee_review = df_fact[fact_cols].copy()

    dim_date.to_csv(WAREHOUSE_DIR / "dim_date.csv", index=False, encoding="utf-8-sig")
    dim_roaster.to_csv(WAREHOUSE_DIR / "dim_roaster.csv", index=False, encoding="utf-8-sig")
    dim_origin.to_csv(WAREHOUSE_DIR / "dim_origin.csv", index=False, encoding="utf-8-sig")
    dim_coffee_profile.to_csv(WAREHOUSE_DIR / "dim_coffee_profile.csv", index=False, encoding="utf-8-sig")
    fact_coffee_review.to_csv(WAREHOUSE_DIR / "fact_coffee_review.csv", index=False, encoding="utf-8-sig")

    # =========================================================================
    # Load into SQLite Warehouse
    # =========================================================================
    if SQLITE_PATH.exists():
        SQLITE_PATH.unlink()

    ddl_sql = SCHEMA_SQL_PATH.read_text(encoding="utf-8")
    conn = sqlite3.connect(SQLITE_PATH)
    try:
        conn.executescript(ddl_sql)
        conn.execute("PRAGMA foreign_keys = ON;")

        fact_sql = fact_coffee_review.where(pd.notna(fact_coffee_review), None)
        dim_date.to_sql("dim_date", conn, if_exists="append", index=False)
        dim_roaster.to_sql("dim_roaster", conn, if_exists="append", index=False)
        dim_origin.to_sql("dim_origin", conn, if_exists="append", index=False)
        dim_coffee_profile.to_sql("dim_coffee_profile", conn, if_exists="append", index=False)
        fact_sql.to_sql("fact_coffee_review", conn, if_exists="append", index=False)
        conn.commit()
    finally:
        conn.close()

    # =========================================================================
    # Cleaning Audit Report
    # =========================================================================
    price_valid_df = df_cleaned[df_cleaned["has_price_flag"] == 1]
    report_data = {
        "raw_profile": raw_profile,
        "cleaning_summary": {
            "raw_rows": int(raw_count),
            "rejected_rows": int(len(df_rejected)),
            "clean_rows": int(clean_count),
            "retention_rate_pct": round((clean_count / raw_count) * 100, 2),
            "unique_roasters": int(len(dim_roaster)),
            "unique_origins": int(len(dim_origin)),
            "unique_months": int(len(dim_date)),
            "unique_coffee_profiles": int(len(dim_coffee_profile)),
            "price_normalized_count": int(len(price_valid_df)),
            "price_coverage_pct": round((len(price_valid_df) / clean_count) * 100, 2),
            "avg_rating_score": round(float(df_cleaned["rating_score"].mean()), 2),
            "avg_price_per_100g_usd": round(float(price_valid_df["price_per_100g_usd"].mean()), 2)
            if len(price_valid_df) > 0
            else None,
            "single_origin_count": int((df_cleaned["is_single_origin_flag"] == 1).sum()),
        },
        "reject_breakdown": df_rejected["reject_reason"].value_counts().to_dict(),
    }

    (PROCESSED_DIR / "cleaning_report.json").write_text(
        json.dumps(report_data, indent=2, ensure_ascii=False),
        encoding="utf-8",
    )

    md_lines = [
        "# Laporan Audit Data Cleaning & ETL Pipeline (Specialty Coffee)",
        "",
        "## 1. Ringkasan Before vs After",
        "",
        "| Metrik Kualitas Data | Sebelum Cleaning (Raw) | Sesudah Cleaning (Warehouse) |",
        "| :--- | ---: | ---: |",
        f"| Total Baris Ulasan Kopi | {raw_count:,} | {clean_count:,} |",
        f"| Baris Duplikat / Ditolak (Quarantine) | - | {len(df_rejected):,} |",
        f"| Harga Mata Uang Non-USD (NT$, Kč, £, SGD, AU$, HK$) | {raw_profile['raw_non_usd_prices']:,} | 0 (dikonversi ke USD) |",
        f"| Satuan Berat Campuran (oz vs gram -> standar 100g) | {raw_profile['raw_ounce_units']:,} oz / {raw_profile['raw_gram_units']:,} g | {len(price_valid_df):,} terstandarisasi USD/100g |",
        f"| Format Kapsul / Pod (non-gram berat) | {raw_profile['raw_capsule_or_pod_prices']:,} | Ditandai `has_price_flag = 0` & `Capsule / Pod` |",
        f"| Ekstraksi Negara Asal (*Origin*) | Tidak terstruktur di judul | {len(dim_origin):,} origin terklasifikasi |",
        "",
        "## 2. Rincian Baris Ditolak (`rejected_rows.csv`)",
        "",
    ]
    for reason, cnt in report_data["reject_breakdown"].items():
        md_lines.append(f"- **{reason}**: {cnt} baris")
    if not report_data["reject_breakdown"]:
        md_lines.append("- Tidak ada baris yang ditolak.")

    md_lines.extend(
        [
            "",
            "## 3. Ringkasan Tabel Star Schema (`data/warehouse/`)",
            "",
            "| Tabel | Jenis | Jumlah Baris |",
            "| :--- | :--- | ---: |",
            f"| `fact_coffee_review` | Fact Table | {len(fact_coffee_review):,} |",
            f"| `dim_date` | Dimension | {len(dim_date):,} |",
            f"| `dim_roaster` | Dimension | {len(dim_roaster):,} |",
            f"| `dim_origin` | Dimension | {len(dim_origin):,} |",
            f"| `dim_coffee_profile` | Junk Dimension | {len(dim_coffee_profile):,} |",
        ]
    )
    (PROCESSED_DIR / "cleaning_report.md").write_text("\n".join(md_lines), encoding="utf-8")

    logger.info("ETL complete. SQLite DW saved at %s", SQLITE_PATH)


if __name__ == "__main__":
    main()
