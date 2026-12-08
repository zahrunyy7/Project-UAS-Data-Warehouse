PRAGMA foreign_keys = ON;

CREATE TABLE IF NOT EXISTS dim_date (
    date_key      INTEGER PRIMARY KEY,
    year_month    VARCHAR(7) NOT NULL UNIQUE,
    year          INTEGER NOT NULL,
    quarter       VARCHAR(2) NOT NULL,
    month_num     INTEGER NOT NULL CHECK (month_num BETWEEN 1 AND 12),
    month_name    VARCHAR(15) NOT NULL,
    season_label  VARCHAR(25) NOT NULL
);

CREATE TABLE IF NOT EXISTS dim_roaster (
    roaster_key           INTEGER PRIMARY KEY AUTOINCREMENT,
    roaster_nk            VARCHAR(150) NOT NULL UNIQUE,
    roaster_name          VARCHAR(150) NOT NULL,
    roaster_activity_tier VARCHAR(30) NOT NULL
);

CREATE TABLE IF NOT EXISTS dim_origin (
    origin_key            INTEGER PRIMARY KEY AUTOINCREMENT,
    origin_nk             VARCHAR(100) NOT NULL UNIQUE,
    origin_country        VARCHAR(100) NOT NULL,
    origin_region         VARCHAR(50) NOT NULL,
    is_single_origin_flag INTEGER NOT NULL CHECK (is_single_origin_flag IN (0, 1))
);

CREATE TABLE IF NOT EXISTS dim_coffee_profile (
    coffee_profile_key INTEGER PRIMARY KEY AUTOINCREMENT,
    brew_category      VARCHAR(40) NOT NULL,
    flavor_family      VARCHAR(40) NOT NULL,
    rating_tier        VARCHAR(30) NOT NULL,
    price_tier         VARCHAR(40) NOT NULL,
    price_tier_order   INTEGER NOT NULL CHECK (price_tier_order BETWEEN 0 AND 4),
    UNIQUE (brew_category, flavor_family, rating_tier, price_tier)
);

CREATE TABLE IF NOT EXISTS fact_coffee_review (
    review_fact_id        INTEGER PRIMARY KEY AUTOINCREMENT,
    review_slug_nk        VARCHAR(180) NOT NULL UNIQUE,
    date_key              INTEGER NOT NULL,
    roaster_key           INTEGER NOT NULL,
    origin_key            INTEGER NOT NULL,
    coffee_profile_key    INTEGER NOT NULL,
    review_count          INTEGER NOT NULL DEFAULT 1 CHECK (review_count = 1),
    has_price_flag        INTEGER NOT NULL CHECK (has_price_flag IN (0, 1)),
    descriptor_word_count INTEGER NOT NULL DEFAULT 0 CHECK (descriptor_word_count >= 0),
    rating_score          INTEGER NOT NULL CHECK (rating_score BETWEEN 50 AND 100),
    pack_price_usd        DECIMAL(12,2) NULL CHECK (pack_price_usd IS NULL OR pack_price_usd > 0),
    pack_weight_grams     DECIMAL(12,2) NULL CHECK (pack_weight_grams IS NULL OR pack_weight_grams > 0),
    price_per_100g_usd    DECIMAL(12,2) NULL CHECK (price_per_100g_usd IS NULL OR price_per_100g_usd > 0),
    FOREIGN KEY (date_key)           REFERENCES dim_date(date_key),
    FOREIGN KEY (roaster_key)        REFERENCES dim_roaster(roaster_key),
    FOREIGN KEY (origin_key)         REFERENCES dim_origin(origin_key),
    FOREIGN KEY (coffee_profile_key) REFERENCES dim_coffee_profile(coffee_profile_key)
);

CREATE INDEX IF NOT EXISTS idx_fact_date      ON fact_coffee_review(date_key);
CREATE INDEX IF NOT EXISTS idx_fact_roaster   ON fact_coffee_review(roaster_key);
CREATE INDEX IF NOT EXISTS idx_fact_origin    ON fact_coffee_review(origin_key);
CREATE INDEX IF NOT EXISTS idx_fact_profile   ON fact_coffee_review(coffee_profile_key);
CREATE INDEX IF NOT EXISTS idx_dim_date_ym    ON dim_date(year, month_num);
