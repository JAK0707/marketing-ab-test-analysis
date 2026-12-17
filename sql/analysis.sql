-- =============================================================================
-- Marketing A/B Test - business questions in SQL (DuckDB dialect)
-- Table `ab` = data/processed/ab_clean.parquet (created by scripts/run_sql.py)
-- Columns: user_id, test_group ('ad'|'psa'), converted, converted_int (0/1),
--          total_ads, most_ads_day, most_ads_hour, ads_bucket, ads_bucket_order,
--          day_order (Mon=1), daypart
-- Each query starts with "-- @name:" and "-- @question:" lines; run_sql.py
-- splits the file on those markers. Rates are returned in percent (_pct) and
-- lifts in percentage points (_pp).
-- =============================================================================

-- @name: q01_conversion_by_group
-- @question: What is the conversion rate of the ad group vs the PSA (control) group, and what is the absolute and relative lift?
WITH g AS (
    SELECT test_group,
           COUNT(*)            AS users,
           SUM(converted_int)  AS conversions,
           AVG(converted_int)  AS conv_rate
    FROM ab
    GROUP BY test_group
),
w AS (
    SELECT *,
           MAX(CASE WHEN test_group = 'psa' THEN conv_rate END) OVER () AS psa_rate,
           SUM(users) OVER ()                                          AS all_users
    FROM g
)
SELECT test_group,
       users,
       ROUND(100.0 * users / all_users, 2)                         AS share_of_users_pct,
       conversions,
       ROUND(100 * conv_rate, 4)                                   AS conv_rate_pct,
       CASE WHEN test_group <> 'psa'
            THEN ROUND(100 * (conv_rate - psa_rate), 4) END        AS abs_lift_vs_psa_pp,
       CASE WHEN test_group <> 'psa'
            THEN ROUND(100 * (conv_rate - psa_rate) / psa_rate, 2) END AS relative_lift_vs_psa_pct
FROM w
ORDER BY test_group;

-- @name: q02_exposure_balance_by_group
-- @question: Did both groups receive a comparable volume of impressions (a check that the comparison is fair)?
SELECT test_group,
       COUNT(*)                                             AS users,
       ROUND(AVG(total_ads), 2)                             AS avg_ads,
       MEDIAN(total_ads)                                    AS median_ads,
       QUANTILE_CONT(total_ads, 0.90)                       AS p90_ads,
       MAX(total_ads)                                       AS max_ads,
       SUM(total_ads)                                       AS total_impressions
FROM ab
GROUP BY test_group
ORDER BY test_group;

-- @name: q03_conversion_by_ads_bucket_per_group
-- @question: How does conversion change with ad exposure, for each group?
SELECT ads_bucket,
       SUM(CASE WHEN test_group = 'ad'  THEN 1 ELSE 0 END)                AS ad_users,
       ROUND(100 * AVG(CASE WHEN test_group = 'ad'  THEN converted_int END), 3) AS ad_conv_rate_pct,
       SUM(CASE WHEN test_group = 'psa' THEN 1 ELSE 0 END)                AS psa_users,
       ROUND(100 * AVG(CASE WHEN test_group = 'psa' THEN converted_int END), 3) AS psa_conv_rate_pct
FROM ab
GROUP BY ads_bucket, ads_bucket_order
ORDER BY ads_bucket_order;

-- @name: q04_stratified_lift_by_ads_bucket
-- @question: Does the ad-vs-PSA lift hold at every exposure level (stratified comparison)?
WITH s AS (
    SELECT ads_bucket, ads_bucket_order, test_group,
           COUNT(*)           AS users,
           SUM(converted_int) AS conversions,
           AVG(converted_int) AS rate
    FROM ab
    GROUP BY ads_bucket, ads_bucket_order, test_group
),
p AS (
    SELECT ads_bucket, ads_bucket_order,
           MAX(CASE WHEN test_group = 'ad'  THEN rate  END) AS ad_rate,
           MAX(CASE WHEN test_group = 'psa' THEN rate  END) AS psa_rate,
           MAX(CASE WHEN test_group = 'psa' THEN users END) AS psa_users,
           MAX(CASE WHEN test_group = 'psa' THEN conversions END) AS psa_conversions
    FROM s
    GROUP BY ads_bucket, ads_bucket_order
)
SELECT ads_bucket,
       ROUND(100 * ad_rate, 3)                            AS ad_conv_rate_pct,
       ROUND(100 * psa_rate, 3)                           AS psa_conv_rate_pct,
       ROUND(100 * (ad_rate - psa_rate), 3)               AS abs_lift_pp,
       ROUND(100 * (ad_rate - psa_rate) / NULLIF(psa_rate, 0), 1) AS relative_lift_pct,
       psa_users,
       psa_conversions,
       CASE WHEN ad_rate > psa_rate THEN 'ad higher' ELSE 'psa higher or equal' END AS direction
FROM p
ORDER BY ads_bucket_order;

-- @name: q05_cumulative_share_of_conversions_by_ads_bucket
-- @question: What share of all conversions (and users) comes from each exposure bucket, cumulatively?
WITH b AS (
    SELECT ads_bucket, ads_bucket_order,
           COUNT(*)           AS users,
           SUM(converted_int) AS conversions
    FROM ab
    GROUP BY ads_bucket, ads_bucket_order
)
SELECT ads_bucket,
       users,
       conversions,
       ROUND(100.0 * conversions / users, 3)                                   AS conv_rate_pct,
       ROUND(100.0 * users / SUM(users) OVER (), 2)                            AS share_of_users_pct,
       ROUND(100.0 * conversions / SUM(conversions) OVER (), 2)                AS share_of_conversions_pct,
       ROUND(100.0 * SUM(users) OVER (ORDER BY ads_bucket_order
                     ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW)
                   / SUM(users) OVER (), 2)                                     AS cum_share_of_users_pct,
       ROUND(100.0 * SUM(conversions) OVER (ORDER BY ads_bucket_order
                     ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW)
                   / SUM(conversions) OVER (), 2)                               AS cum_share_of_conversions_pct
FROM b
ORDER BY ads_bucket_order;

-- @name: q06_conversion_by_day_ad_group
-- @question: On which day of peak exposure do ad-group users convert best?
WITH d AS (
    SELECT most_ads_day, day_order,
           COUNT(*)           AS users,
           SUM(converted_int) AS conversions,
           AVG(converted_int) AS rate
    FROM ab
    WHERE test_group = 'ad'
    GROUP BY most_ads_day, day_order
)
SELECT most_ads_day,
       users,
       conversions,
       ROUND(100 * rate, 3)                                             AS conv_rate_pct,
       ROUND(100 * rate / (SUM(conversions) OVER () / SUM(users) OVER ()), 1) AS index_vs_avg,
       RANK() OVER (ORDER BY rate DESC)                                  AS rank_by_rate
FROM d
ORDER BY day_order;

-- @name: q07_conversion_by_hour_ad_group
-- @question: At which hour of peak exposure do ad-group users convert best?
WITH h AS (
    SELECT most_ads_hour,
           COUNT(*)           AS users,
           SUM(converted_int) AS conversions,
           AVG(converted_int) AS rate
    FROM ab
    WHERE test_group = 'ad'
    GROUP BY most_ads_hour
)
SELECT most_ads_hour,
       users,
       conversions,
       ROUND(100 * rate, 3)                                             AS conv_rate_pct,
       ROUND(100 * rate / (SUM(conversions) OVER () / SUM(users) OVER ()), 1) AS index_vs_avg,
       RANK() OVER (ORDER BY rate DESC)                                  AS rank_by_rate
FROM h
ORDER BY most_ads_hour;

-- @name: q08_day_hour_heatmap_ad_group
-- @question: Day x hour heatmap of ad-group conversion rate (%) - where are the hot spots?
SELECT most_ads_hour AS hour,
       ROUND(100 * AVG(CASE WHEN day_order = 1 THEN converted_int END), 2) AS mon,
       ROUND(100 * AVG(CASE WHEN day_order = 2 THEN converted_int END), 2) AS tue,
       ROUND(100 * AVG(CASE WHEN day_order = 3 THEN converted_int END), 2) AS wed,
       ROUND(100 * AVG(CASE WHEN day_order = 4 THEN converted_int END), 2) AS thu,
       ROUND(100 * AVG(CASE WHEN day_order = 5 THEN converted_int END), 2) AS fri,
       ROUND(100 * AVG(CASE WHEN day_order = 6 THEN converted_int END), 2) AS sat,
       ROUND(100 * AVG(CASE WHEN day_order = 7 THEN converted_int END), 2) AS sun,
       COUNT(*)                                                             AS users_all_days
FROM ab
WHERE test_group = 'ad'
GROUP BY most_ads_hour
ORDER BY most_ads_hour;

-- @name: q09_share_of_conversions_by_daypart
-- @question: How are users and conversions distributed across dayparts (ad group)?
WITH p AS (
    SELECT daypart,
           MIN(most_ads_hour)  AS first_hour,
           COUNT(*)            AS users,
           SUM(converted_int)  AS conversions
    FROM ab
    WHERE test_group = 'ad'
    GROUP BY daypart
)
SELECT daypart,
       users,
       conversions,
       ROUND(100.0 * conversions / users, 3)                    AS conv_rate_pct,
       ROUND(100.0 * users / SUM(users) OVER (), 2)             AS share_of_users_pct,
       ROUND(100.0 * conversions / SUM(conversions) OVER (), 2) AS share_of_conversions_pct
FROM p
ORDER BY first_hour;

-- @name: q10_top10_day_hour_slots
-- @question: Which 10 day-hour slots have the highest ad-group conversion rate (slots with at least 1,000 users)?
WITH slots AS (
    SELECT most_ads_day, day_order, most_ads_hour,
           COUNT(*)           AS users,
           SUM(converted_int) AS conversions,
           AVG(converted_int) AS rate
    FROM ab
    WHERE test_group = 'ad'
    GROUP BY most_ads_day, day_order, most_ads_hour
    HAVING COUNT(*) >= 1000
),
ranked AS (
    SELECT *,
           ROW_NUMBER() OVER (ORDER BY rate DESC, users DESC) AS slot_rank,
           (SELECT AVG(converted_int) FROM ab WHERE test_group = 'ad') AS ad_avg
    FROM slots
)
SELECT slot_rank,
       most_ads_day,
       most_ads_hour,
       users,
       conversions,
       ROUND(100 * rate, 3)          AS conv_rate_pct,
       ROUND(rate / ad_avg, 2)       AS x_ad_average
FROM ranked
WHERE slot_rank <= 10
ORDER BY slot_rank;

-- @name: q11_lift_by_day
-- @question: Is the ad-vs-PSA lift consistent across days of the week?
WITH s AS (
    SELECT most_ads_day, day_order,
           AVG(CASE WHEN test_group = 'ad'  THEN converted_int END) AS ad_rate,
           AVG(CASE WHEN test_group = 'psa' THEN converted_int END) AS psa_rate,
           SUM(CASE WHEN test_group = 'psa' THEN 1 ELSE 0 END)      AS psa_users
    FROM ab
    GROUP BY most_ads_day, day_order
)
SELECT most_ads_day,
       ROUND(100 * ad_rate, 3)                         AS ad_conv_rate_pct,
       ROUND(100 * psa_rate, 3)                        AS psa_conv_rate_pct,
       ROUND(100 * (ad_rate - psa_rate), 3)            AS abs_lift_pp,
       ROUND(100 * (ad_rate - psa_rate) / psa_rate, 1) AS relative_lift_pct,
       psa_users
FROM s
ORDER BY day_order;

-- @name: q12_conversion_by_exposure_decile
-- @question: How concentrated are conversions among the most-exposed users (deciles of total_ads via NTILE)?
WITH d AS (
    SELECT *, NTILE(10) OVER (ORDER BY total_ads, user_id) AS exposure_decile
    FROM ab
),
agg AS (
    SELECT exposure_decile,
           MIN(total_ads)     AS min_ads,
           MAX(total_ads)     AS max_ads,
           COUNT(*)           AS users,
           SUM(converted_int) AS conversions
    FROM d
    GROUP BY exposure_decile
)
SELECT exposure_decile,
       min_ads,
       max_ads,
       users,
       conversions,
       ROUND(100.0 * conversions / users, 3)                                      AS conv_rate_pct,
       ROUND(100.0 * conversions / SUM(conversions) OVER (), 2)                   AS share_of_conversions_pct,
       ROUND(100.0 * SUM(conversions) OVER (ORDER BY exposure_decile DESC
                     ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW)
                   / SUM(conversions) OVER (), 2)                                  AS cum_share_from_top_pct
FROM agg
ORDER BY exposure_decile;
