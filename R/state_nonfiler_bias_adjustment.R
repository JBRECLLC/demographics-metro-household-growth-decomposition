## ============================================================================
## state_nonfiler_bias_adjustment.R
##
## Purpose: Formalize state_bias_adjustment_non_filers_excl_65plus.xlsx into a
##          reproducible R pipeline. Reproduces, per state, the two summary
##          data points from the 'summary' tab (averaged over ASEC years
##          2011-2025), PLUS applies the 0.70-1.30 trim to the mobility ratio
##          that was previously a manual step outside the workbook.
##
## Replicates, formula-for-formula:
##   'filers under 65'     -> MIGRATE1 x STATEFIP, filtered RELATE(101) &
##                             FILESTAT(1-5), weight ASECWTH, by YEAR
##   'non-filers under 65' -> same, filtered FILESTAT(6)
##   'total households'    -> RELATE(101) only (no FILESTAT filter), by YEAR
##   'cleaner'              -> per-state, per-year: move rate, mobility ratio,
##                             pct of total hhs -> averaged across years
##   'summary'/'ranked summary' -> the two final data points per state
##   [NEW] trim              -> mobility ratio clipped to [0.70, 1.30]
##
## KEY DEFINITIONS (matched exactly to the existing workbook -- verified
## against the workbook's own formulas, not re-derived independently):
##   - Household-level: RELATE == 101 (household head/householder only)
##   - 'filers under 65' / 'non-filers under 65' tabs are ALSO filtered to
##     AGE(0-64) -- i.e. the household HEAD is under 65. This filter isn't
##     in the tabs' metadata block but was confirmed directly. It does NOT
##     apply to the 'total households' denominator, which stays unfiltered
##     by age (every household, any head age).
##   - FILESTAT 1-5 = filer (under 65); FILESTAT == 6 = Nonfiler
##     (IPUMS CPS docs confirm FILESTAT==6 is specifically "Nonfiler")
##   - Weight: HSDAWT (used in the original workbook) is an SDA-tool-only
##     weight and can't be pulled through the microdata extract API. Its
##     extract-accessible equivalent is ASECWTH (household weight for ASEC
##     data) -- IPUMS documents them as identical in all years covered here.
##   - 2014 ASEC split-panel fix: the 2014 sample was fielded with 5/8 of
##     households given the traditional income questions (HFLAG=0) and 3/8
##     given a redesigned set (HFLAG=1), each independently weighted to
##     represent the full US population. Left unfiltered, pooling both
##     panels silently DOUBLES the 2014 population and skews FILESTAT
##     classification (which is sensitive to the income-question version).
##     Census/IPUMS guidance: use HFLAG=0 when comparing 2014 to any other
##     year, which is what this script now does -- confirmed against the
##     original workbook, whose 2014 total-household count matches the
##     HFLAG=0-only figure, not the pooled one.
##   - MIGRATE1 codes present in this table: 1 Same house, 3 Moved within
##     county, 4 Moved within state/diff county, 5 Moved between states,
##     6 Abroad
##   - "eligible" (denominator) = codes {1,3,4,5} -- excludes Abroad movers
##   - "moved" (numerator)      = codes {4,5}     -- county-crossing or
##     state-crossing moves only; excludes same-county moves. This is
##     narrower than "any move" -- matches the workbook, not the broader
##     definition used in the earlier composition script.
##   - pct_of_total_hhs = nonfiler eligible HH / ALL households (RELATE=101,
##     no FILESTAT filter) -- i.e. the nonfiler eligible pop as a share of
##     every household, not just eligible ones
##   - mobility_ratio = nonfiler move rate / filer move rate
##
## Output: state_nonfiler_bias_adjustment.xlsx with:
##   1. state_year_detail  - every state x year, all intermediate figures
##                           (for auditing against the old 'cleaner' tab)
##   2. summary            - state, avg_pct_of_total_hhs, avg_mobility_ratio,
##                           avg_mobility_ratio_trimmed  [0.70, 1.30]
##   3. ranked_summary      - summary, sorted descending by avg_pct_of_total_hhs
## ============================================================================

library(ipumsr)
library(tidyverse)
library(haven)
library(openxlsx)

## ---------------------------------------------------------------------------
## 0. Config
## ---------------------------------------------------------------------------

# set_ipums_api_key("YOUR_API_KEY_HERE", save = TRUE)  # uncomment if needed

SAMPLE_YEARS <- 2011:2025
TRIM_MIN     <- 0.70
TRIM_MAX     <- 1.30

## Paths are relative to the project root -- open the .Rproj first.
if (!dir.exists("inputs")) stop("Can't find the inputs folder. Open metro-household-growth-decomposition.Rproj (or setwd() to the repo root) and rerun.")
IN_DIR  <- "ipums_extracts"   # raw IPUMS CPS download
OUT_DIR <- "outputs"

if (!dir.exists(IN_DIR))  dir.create(IN_DIR, recursive = TRUE)
if (!dir.exists(OUT_DIR)) dir.create(OUT_DIR, recursive = TRUE)

## ---------------------------------------------------------------------------
## 1. Define and submit the IPUMS CPS extract (all states, 2011-2025 ASEC)
## ---------------------------------------------------------------------------

cps_samples <- paste0("cps", SAMPLE_YEARS, "_03s")

cps_extract_def <- define_extract_micro(
  collection  = "cps",
  description = "State nonfiler bias adjustment - formalized from workbook",
  samples = cps_samples,
  variables = c("STATEFIP", "YEAR", "AGE", "RELATE", "FILESTAT", "MIGRATE1", "ASECWTH", "HFLAG")
)

cps_extract_submitted <- submit_extract(cps_extract_def)
cps_extract_complete   <- wait_for_extract(cps_extract_submitted)
cps_filepath           <- download_extract(cps_extract_complete, download_dir = IN_DIR)

## ---------------------------------------------------------------------------
## 2. Read and prep -- household-level (RELATE == 101)
## ---------------------------------------------------------------------------

cps_raw <- read_ipums_micro(cps_filepath)

hh <- cps_raw %>%
  filter(RELATE == 101) %>%   # household heads only -> one row per household
  filter(is.na(HFLAG) | HFLAG == 0) %>%
  # HFLAG is TRUE NA (not a 0/NIU code) in every year except 2014, so
  # `HFLAG != 1` would silently drop every non-2014 row via dplyr's NA
  # handling. This keeps: all non-2014 years (HFLAG is NA -> pass through)
  # plus 2014's traditional panel (HFLAG == 0); drops 2014's HFLAG == 1
  # redesign panel.
  mutate(
    state       = as.character(as_factor(STATEFIP)),
    filer_group = case_when(
      FILESTAT %in% 1:5 ~ "Filer",
      FILESTAT == 6      ~ "Nonfiler",
      TRUE                ~ NA_character_
    ),
    # eligible = anything but Abroad (code 6); moved = crossed county/state line
    eligible = MIGRATE1 %in% c(1, 3, 4, 5),
    moved    = MIGRATE1 %in% c(4, 5)
  )

# 'total households' tab: RELATE(101) only, NOT age-filtered -- every
# household regardless of the head's age
hh_all_ages <- hh

# 'filers under 65' / 'non-filers under 65' tabs: RELATE(101) AND head
# AGE(0-64) -- this is the filter that was missing from the exported
# metadata block but confirmed directly
hh_under65 <- hh %>% filter(AGE < 65)

## ---------------------------------------------------------------------------
## 3. Per state-year: total households (RELATE=101 only, ALL ages)
##    -- mirrors the 'total households' tab exactly (no age filter)
## ---------------------------------------------------------------------------

total_hh_by_state_year <- hh_all_ages %>%
  group_by(state, YEAR) %>%
  summarise(total_hh = sum(ASECWTH), .groups = "drop")

## ---------------------------------------------------------------------------
## 4. Per state-year: filer / nonfiler eligible & moved counts, move rates
##    (mirrors 'filers under 65' / 'non-filers under 65' + 'cleaner' rows --
##    uses hh_under65, i.e. RELATE=101 AND head AGE(0-64))
## ---------------------------------------------------------------------------

filer_nonfiler_by_state_year <- hh_under65 %>%
  filter(!is.na(filer_group)) %>%
  group_by(state, YEAR, filer_group) %>%
  summarise(
    eligible_wtd = sum(ASECWTH[eligible]),
    moved_wtd    = sum(ASECWTH[eligible & moved]),
    move_rate    = moved_wtd / eligible_wtd,
    .groups = "drop"
  )

## ---------------------------------------------------------------------------
## 5. Combine into state_year_detail (one row per state-year)
## ---------------------------------------------------------------------------

state_year_detail <- filer_nonfiler_by_state_year %>%
  select(state, YEAR, filer_group, eligible_wtd, moved_wtd, move_rate) %>%
  pivot_wider(
    names_from  = filer_group,
    values_from = c(eligible_wtd, moved_wtd, move_rate),
    names_glue  = "{filer_group}_{.value}"
  ) %>%
  left_join(total_hh_by_state_year, by = c("state", "YEAR")) %>%
  mutate(
    pct_of_total_hhs = Nonfiler_eligible_wtd / total_hh,
    mobility_ratio    = Nonfiler_move_rate / Filer_move_rate
  ) %>%
  arrange(state, YEAR)

## ---------------------------------------------------------------------------
## 6. Average across years 2011-2025 -> the two 'summary' tab data points
## ---------------------------------------------------------------------------

summary_tbl <- state_year_detail %>%
  group_by(state) %>%
  summarise(
    avg_pct_of_total_hhs         = mean(pct_of_total_hhs, na.rm = TRUE),
    avg_mobility_ratio            = mean(mobility_ratio, na.rm = TRUE),
    .groups = "drop"
  ) %>%
  mutate(
    # [NEW] the trim that was previously a manual step outside the workbook
    avg_mobility_ratio_trimmed = pmin(pmax(avg_mobility_ratio, TRIM_MIN), TRIM_MAX)
  ) %>%
  arrange(state)

ranked_summary <- summary_tbl %>%
  arrange(desc(avg_pct_of_total_hhs)) %>%
  mutate(rank = row_number()) %>%
  select(rank, state, avg_pct_of_total_hhs, avg_mobility_ratio, avg_mobility_ratio_trimmed)

## ---------------------------------------------------------------------------
## 7. Console readout
## ---------------------------------------------------------------------------

cat("\n=== Summary (first 10 states, alphabetical) ===\n")
print(summary_tbl %>%
        mutate(across(where(is.numeric), ~ round(.x, 4))) %>%
        head(10))

cat("\n=== Ranked by avg pct of total hhs (top 10) ===\n")
print(ranked_summary %>%
        mutate(across(where(is.numeric) & !matches("rank"), ~ round(.x, 4))) %>%
        head(10))

## ---------------------------------------------------------------------------
## 8. Write workbook
## ---------------------------------------------------------------------------

wb <- createWorkbook()
addWorksheet(wb, "state_year_detail")
addWorksheet(wb, "summary")
addWorksheet(wb, "ranked_summary")

writeData(wb, "state_year_detail", state_year_detail)
writeData(wb, "summary", summary_tbl)
writeData(wb, "ranked_summary", ranked_summary)

saveWorkbook(wb, file.path(OUT_DIR, "state_nonfiler_bias_adjustment.xlsx"), overwrite = TRUE)

cat("\nDone. Workbook written to:",
    file.path(OUT_DIR, "state_nonfiler_bias_adjustment.xlsx"), "\n")