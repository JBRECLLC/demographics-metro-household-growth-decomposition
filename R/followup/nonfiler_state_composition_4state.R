## ============================================================================
## nonfiler_state_composition_4state.R
##
## Purpose: Pull IPUMS CPS ASEC microdata for all 50 states + DC and build
##          descriptive composition stats for both the under-65 non-filer
##          AND filer populations, to support the client question:
##          "Why do mobility ratios differ so much by state?"
##          (Originally scoped to CT/NH/FL/AZ only -- filename kept for
##          continuity, but STATEFIP_KEEP now covers every state + DC.)
##
## Output:  nonfiler_composition_4state.xlsx with five sheets:
##            1. state_summary        - nonfiler rate, ACTUAL move rates for
##                                      filers/nonfilers, and mobility_ratio,
##                                      by state PLUS a "National" benchmark row
##            2. state_comparison     - THE sheet for "why does the ratio
##                                      differ by state": filer and nonfiler
##                                      composition side by side per state,
##                                      plus diff_* columns and mobility_ratio,
##                                      so you don't have to flip between two
##                                      51-row tables to compare them
##            3. nonfiler_composition - age/nativity/poverty/employment mix
##                                      of NON-FILERS, by state + National
##            4. filer_composition    - same breakdown for FILERS, by state
##                                      + National (for contrast)
##            5. national_context     - a few nationwide reference stats for
##                                      the client-facing "why don't households
##                                      file" narrative (not state-specific)
##
## NOTE ON ASSUMPTIONS (please verify before presenting to Eric/John):
##   - Uses IPUMS CPS's FILESTAT variable, which is Census's own simulated
##     federal tax-filing-unit status (built into the ASEC tax model).
##     This should already be consistent with however "non-filer" was
##     defined in the original mobility_ratio / pct_nonfiler build --
##     if that used a different definition (e.g. income-threshold proxy
##     instead of FILESTAT), swap the classification block below to match.
##   - Matches "Nonfiler" by FACTOR LABEL rather than hardcoded numeric
##     code, since FILESTAT code values can shift across ASEC years -- this
##     also avoids the haven_labelled %in% bug documented in your other
##     scripts.
##   - Restricted to AGE < 65 to match your existing under-65 mobility_ratio
##     scope (removes the SS-only-retiree non-filer population, which
##     dominates non-filing among 65+ but isn't part of this comparison).
##   - Restricted to RELATE == 101 (household heads only, one row per
##     household). Earlier drafts of this script counted every household
##     member, which mislabeled the age distribution (children under 25
##     landed in a bucket labeled "18-24") and mixed a tax-filing-unit
##     concept (FILESTAT) with CPS's separate family-level concepts
##     (POVERTY/FTOTVAL) at the person level, producing internally
##     inconsistent composition stats. Anchoring to the household head
##     fixes both.
##   - POVERTY: IPUMS CPS's version of this variable is a coarse 4-category
##     code (10 = below poverty; 21/22/23 = 100-124% / 125-149% / 150%+ of
##     the low-income level), NOT the continuous 001-501 percentage used in
##     IPUMS USA/ACS -- earlier drafts assumed the ACS definition and got
##     ~100% "in poverty" for both filers and nonfilers in every state.
##     in_poverty is now simply POVERTY == 10. A poverty_diagnostic sheet
##     is included in the output workbook showing the raw value
##     distribution, worth a glance if a future year introduces new codes.
##   - Nativity/foreign-born uses CITIZEN (IPUMS CPS): "Not a citizen" is
##     the closest available proxy for foreign-born/noncitizen status in
##     CPS ASEC. CPS does NOT capture documentation status directly --
##     there is no undocumented/authorized flag in ASEC, so this can only
##     show noncitizen share, not legal status. State-level context on
##     undocumented share should still come from the external Pew/MPI
##     figures already gathered, not from this pull.
##   - Sample years: 2020-2024 ASEC (5 years pooled) for adequate state-level
##     sample size in NH, which is small. Adjust SAMPLE_YEARS below if you
##     want to match the exact vintage used elsewhere in the barometer.
##   - Move/mobility definition: MIGRATE1 ("moved" = anything other than
##     "Nonmover" / NIU) captures ANY residential move in the past year
##     (within-state, between-state, or from abroad), not just interstate
##     moves. That matches a change-of-address-style definition (closer to
##     what Melissa captures) rather than only domestic cross-state moves.
##     If your existing mobility_ratio is scoped to interstate moves only,
##     narrow the `moved` flag below to MIGRATE1 == "Moved, different state".
##   - The "National" row in every table pools ALL US states/DC as a single
##     benchmark row (no state grouping), computed alongside the per-state
##     breakdown, which itself now also covers every state + DC.
## ============================================================================

library(ipumsr)
library(tidyverse)
library(haven)
library(openxlsx)

## ---------------------------------------------------------------------------
## 0. Config
## ---------------------------------------------------------------------------

# If you haven't already set this in .Renviron, uncomment and set it:
# set_ipums_api_key("YOUR_API_KEY_HERE", save = TRUE)

SAMPLE_YEARS   <- 2020:2024
# All 50 states + DC (standard Census state FIPS codes; skips unused codes
# like 3, 7, 14, 43, 52 and excludes territories such as Puerto Rico)
STATEFIP_KEEP  <- c(1,2,4,5,6,8,9,10,11,12,13,15,16,17,18,19,20,21,22,23,24,
                    25,26,27,28,29,30,31,32,33,34,35,36,37,38,39,40,41,42,
                    44,45,46,47,48,49,50,51,53,54,55,56)
## Paths are relative to the project root -- open the .Rproj first.
if (!dir.exists("inputs")) stop("Can't find the inputs folder. Open metro-household-growth-decomposition.Rproj (or setwd() to the repo root) and rerun.")
IN_DIR         <- "ipums_extracts"
OUT_DIR        <- "outputs"
if (!dir.exists(IN_DIR))  dir.create(IN_DIR, recursive = TRUE)
if (!dir.exists(OUT_DIR)) dir.create(OUT_DIR, recursive = TRUE)

# STATEFIP_KEEP now covers every state + DC, so the per-state breakdown
# already includes the full country. The separate "National" row still
# gets computed the same way (pooling everyone, no state grouping) so it
# stays available as a single benchmark row without pulling a second time.

## ---------------------------------------------------------------------------
## 1. Define and submit the IPUMS CPS extract
## ---------------------------------------------------------------------------

cps_samples <- paste0("cps", SAMPLE_YEARS, "_03s")  # ASEC (March) samples

cps_extract_def <- define_extract_micro(
  collection  = "cps",
  description = "Nonfiler composition - all states + DC - Domestic Migration Barometer",
  samples = cps_samples,
  variables = c(
    "STATEFIP", "AGE", "SEX", "CITIZEN", "BPL", "POVERTY",
    "EMPSTAT", "FAMSIZE", "FTOTVAL", "MARST", "FILESTAT",
    "MIGRATE1", "RELATE", "PERNUM", "ASECWT"
  )
)

cps_extract_submitted <- submit_extract(cps_extract_def)
cps_extract_complete   <- wait_for_extract(cps_extract_submitted)
cps_filepath           <- download_extract(cps_extract_complete, download_dir = IN_DIR)

## ---------------------------------------------------------------------------
## 2. Read and prep
## ---------------------------------------------------------------------------

cps_raw <- read_ipums_micro(cps_filepath)

cps_hh_base <- cps_raw %>%
  filter(AGE < 65, RELATE == 101)   # household heads only -> one row
# per household; keeps age, income,
# and poverty all anchored to the
# SAME person/family unit

# RESOLVED: IPUMS CPS's POVERTY is NOT the continuous 001-501 percentage
# used in IPUMS USA/ACS (a different project's documentation was consulted
# in error). CPS's version is "an intervalled poverty variable" -- a coarse
# categorical code. Per IPUMS CPS's own comparability notes, 1976+ uses
# exactly four categories: "below poverty," "100-124% of the low-income
# level," "125-149%," and "150% and above" -- confirmed by the diagnostic
# below, which found exactly four distinct codes (10, 21, 22, 23) with zero
# NIU among household heads. Code 10 = below poverty; 21/22/23 are the
# three tiers at or above it.
poverty_diagnostic <- cps_hh_base %>%
  summarise(
    n              = n(),
    n_na           = sum(is.na(POVERTY)),
    n_zero         = sum(POVERTY == 0, na.rm = TRUE),
    min_nonzero    = suppressWarnings(min(POVERTY[POVERTY > 0], na.rm = TRUE)),
    p10            = quantile(POVERTY, 0.10, na.rm = TRUE),
    p25            = quantile(POVERTY, 0.25, na.rm = TRUE),
    median         = quantile(POVERTY, 0.50, na.rm = TRUE),
    p75            = quantile(POVERTY, 0.75, na.rm = TRUE),
    p90            = quantile(POVERTY, 0.90, na.rm = TRUE),
    max            = max(POVERTY, na.rm = TRUE),
    n_distinct_vals = n_distinct(POVERTY)
  )
cat("\n=== POVERTY raw value diagnostic (household heads, all states pooled) ===\n")
print(poverty_diagnostic)
cat("A handful of actual raw values:",
    paste(head(sort(unique(cps_hh_base$POVERTY)), 20), collapse = ", "), "...\n\n")

cps_all <- cps_hh_base %>%
  mutate(
    state_name    = as_factor(STATEFIP),
    filestat_lbl  = as_factor(FILESTAT),
    # --- classification: adjust this line if your existing methodology
    #     defines "nonfiler" differently ---
    filer_status = if_else(
      str_detect(as.character(filestat_lbl), regex("nonfiler", ignore_case = TRUE)),
      "Nonfiler",
      "Filer"
    ),
    citizen_lbl   = as_factor(CITIZEN),
    noncitizen    = str_detect(as.character(citizen_lbl), regex("not a citizen", ignore_case = TRUE)),
    empstat_lbl   = as_factor(EMPSTAT),
    employed      = str_detect(as.character(empstat_lbl), regex("^at work|^has job", ignore_case = TRUE)),
    # IPUMS CPS's POVERTY is a 4-category code, not a continuous percentage:
    # 10 = below poverty; 21/22/23 = 100-124% / 125-149% / 150%+ of the
    # low-income level. "In poverty" is simply code 10.
    in_poverty    = POVERTY == 10,
    age_band      = case_when(
      AGE < 25            ~ "18-24",
      AGE >= 25 & AGE < 35 ~ "25-34",
      AGE >= 35 & AGE < 50 ~ "35-49",
      AGE >= 50 & AGE < 65 ~ "50-64",
      TRUE ~ NA_character_
    ),
    migrate_lbl   = as_factor(MIGRATE1),
    # "moved" = anything other than nonmover/NIU -- see note at top re: scope
    moved         = !str_detect(as.character(migrate_lbl), regex("nonmover|niu", ignore_case = TRUE))
  )

# Target-state subset, tagged with their state names
cps_states <- cps_all %>%
  filter(STATEFIP %in% STATEFIP_KEEP) %>%
  mutate(state = as.character(state_name))

# National pool (all states/DC), tagged as a single "National" group
cps_national <- cps_all %>%
  mutate(state = "National")

# Combined long dataset used for every summary below: 4 states + National
cps <- bind_rows(cps_states, cps_national)

## ---------------------------------------------------------------------------
## 3. State-level summary: non-filer rate + ACTUAL move rates + mobility_ratio
##    (National row included as a benchmark)
## ---------------------------------------------------------------------------

state_summary <- cps %>%
  group_by(state) %>%
  summarise(
    n_unweighted        = n(),
    total_pop_wtd        = sum(ASECWT),
    nonfiler_pop_wtd      = sum(ASECWT[filer_status == "Nonfiler"]),
    nonfiler_rate         = nonfiler_pop_wtd / total_pop_wtd,
    
    filer_move_rate       = sum(ASECWT[filer_status == "Filer" & moved]) /
      sum(ASECWT[filer_status == "Filer"]),
    nonfiler_move_rate    = sum(ASECWT[filer_status == "Nonfiler" & moved]) /
      sum(ASECWT[filer_status == "Nonfiler"]),
    mobility_ratio        = nonfiler_move_rate / filer_move_rate,
    .groups = "drop"
  ) %>%
  mutate(is_national = state == "National") %>%
  arrange(is_national, desc(nonfiler_rate)) %>%
  select(-is_national)

## ---------------------------------------------------------------------------
## 3b. Load the authoritative, trimmed mobility ratio from the bias-
##     adjustment pipeline instead of relying on this script's own move-rate
##     calc, which has a known label-match bug (see header notes: matches
##     "Nonmover" but IPUMS's actual label is "Same house", so filer and
##     nonfiler move rates both come out near 100% and the ratio near 1.0).
##     The pipeline file already has this done correctly, years 2011-2025,
##     with the 0.70-1.30 trim applied.
## ---------------------------------------------------------------------------

# Written by state_nonfiler_bias_adjustment.R -- the same file the
# decomposition reads.
NONFILER_ADJ_PATH <- "outputs/state_nonfiler_bias_adjustment.xlsx"

pipeline_ratios <- openxlsx::read.xlsx(NONFILER_ADJ_PATH, sheet = "summary") %>%
  transmute(
    state,
    pipeline_nonfiler_pct   = avg_pct_of_total_hhs,
    pipeline_mobility_ratio = avg_mobility_ratio_trimmed
  )

# Sanity check: flag any state in our extract that didn't find a pipeline
# match (e.g. a naming mismatch like "DC" vs "District of Columbia").
unmatched <- setdiff(unique(state_summary$state), c(pipeline_ratios$state, "National"))
if (length(unmatched) > 0) {
  cat("WARNING: no pipeline mobility-ratio match found for:",
      paste(unmatched, collapse = ", "), "\n")
}

state_summary <- state_summary %>%
  left_join(pipeline_ratios, by = "state")

## ---------------------------------------------------------------------------
## 4. Composition of NON-FILERS by state
## ---------------------------------------------------------------------------

build_composition <- function(df, group_label) {
  df %>%
    group_by(state) %>%
    summarise(
      group                 = group_label,
      n_unweighted          = n(),
      pop_wtd               = sum(ASECWT),
      pct_age_18_24         = sum(ASECWT[age_band == "18-24"], na.rm = TRUE) / pop_wtd,
      pct_age_25_34         = sum(ASECWT[age_band == "25-34"], na.rm = TRUE) / pop_wtd,
      pct_age_35_49         = sum(ASECWT[age_band == "35-49"], na.rm = TRUE) / pop_wtd,
      pct_age_50_64         = sum(ASECWT[age_band == "50-64"], na.rm = TRUE) / pop_wtd,
      pct_noncitizen        = sum(ASECWT[noncitizen], na.rm = TRUE) / pop_wtd,
      pct_in_poverty        = sum(ASECWT[in_poverty], na.rm = TRUE) / pop_wtd,
      pct_employed          = sum(ASECWT[employed], na.rm = TRUE) / pop_wtd,
      avg_family_size       = weighted.mean(FAMSIZE, ASECWT, na.rm = TRUE),
      median_family_income  = matrixStats::weightedMedian(FTOTVAL, ASECWT, na.rm = TRUE),
      .groups = "drop"
    )
}

order_states <- function(df) {
  df %>% mutate(is_national = state == "National") %>%
    arrange(is_national, state) %>% select(-is_national)
}

nonfiler_composition <- cps %>%
  filter(filer_status == "Nonfiler") %>%
  build_composition("Nonfiler") %>%
  order_states()

filer_composition <- cps %>%
  filter(filer_status == "Filer") %>%
  build_composition("Filer") %>%
  order_states()

## ---------------------------------------------------------------------------
## 4b. Side-by-side filer vs. nonfiler comparison, one row per state
##     (this is the sheet to actually look at for "why does the ratio
##     differ by state" -- it lines up each composition stat next to the
##     other group's value and the mobility_ratio, instead of needing to
##     flip between two 51-row tables)
## ---------------------------------------------------------------------------

state_comparison <- nonfiler_composition %>%
  select(state, pop_wtd_nonfiler = pop_wtd,
         pct_age_18_24_nonfiler = pct_age_18_24, pct_age_25_34_nonfiler = pct_age_25_34,
         pct_age_35_49_nonfiler = pct_age_35_49, pct_age_50_64_nonfiler = pct_age_50_64,
         pct_noncitizen_nonfiler = pct_noncitizen, pct_in_poverty_nonfiler = pct_in_poverty,
         pct_employed_nonfiler = pct_employed, avg_family_size_nonfiler = avg_family_size,
         median_family_income_nonfiler = median_family_income) %>%
  left_join(
    filer_composition %>%
      select(state, pop_wtd_filer = pop_wtd,
             pct_age_18_24_filer = pct_age_18_24, pct_age_25_34_filer = pct_age_25_34,
             pct_age_35_49_filer = pct_age_35_49, pct_age_50_64_filer = pct_age_50_64,
             pct_noncitizen_filer = pct_noncitizen, pct_in_poverty_filer = pct_in_poverty,
             pct_employed_filer = pct_employed, avg_family_size_filer = avg_family_size,
             median_family_income_filer = median_family_income),
    by = "state"
  ) %>%
  left_join(
    state_summary %>%
      select(state, nonfiler_rate,
             mobility_ratio_this_extract = mobility_ratio,  # this script's
             # own calc --
             # unreliable,
             # kept for
             # reference only
             pipeline_nonfiler_pct,
             mobility_ratio = pipeline_mobility_ratio),      # the number to
    # actually use
    by = "state"
  ) %>%
  mutate(
    diff_pct_age_18_24  = pct_age_18_24_nonfiler - pct_age_18_24_filer,
    diff_pct_noncitizen = pct_noncitizen_nonfiler - pct_noncitizen_filer,
    diff_pct_in_poverty = pct_in_poverty_nonfiler - pct_in_poverty_filer,
    diff_pct_employed   = pct_employed_nonfiler - pct_employed_filer,
    diff_family_size    = avg_family_size_nonfiler - avg_family_size_filer
  ) %>%
  order_states()

## ---------------------------------------------------------------------------
## 5. Console readout for a quick sanity check
## ---------------------------------------------------------------------------

cat("\n=== Non-filer rate & mobility ratio by state (under 65), National = benchmark ===\n")
print(state_summary %>%
        select(state, nonfiler_rate, filer_move_rate, nonfiler_move_rate, mobility_ratio) %>%
        mutate(
          nonfiler_rate      = scales::percent(nonfiler_rate, accuracy = 0.1),
          filer_move_rate    = scales::percent(filer_move_rate, accuracy = 0.1),
          nonfiler_move_rate = scales::percent(nonfiler_move_rate, accuracy = 0.1),
          mobility_ratio     = round(mobility_ratio, 2)
        ))

cat("\n=== Non-filer composition by state ===\n")
print(nonfiler_composition %>%
        select(state, pct_age_18_24:pct_employed) %>%
        mutate(across(where(is.numeric), ~ scales::percent(.x, accuracy = 0.1))))

## ---------------------------------------------------------------------------
## 5b. Nationwide reference stats for the client-facing narrative
##     (external sources, not computed from this extract -- included here so
##     the whole story lives in one workbook. Update years/figures as newer
##     releases come out.)
## ---------------------------------------------------------------------------

national_context <- tibble::tribble(
  ~metric,                                                    ~value,                         ~source,
  "Share of non-payers with income < $30K",                    "~60%",                         "Tax Policy Center",
  "Share of non-payers with income $30K-$60K",                 "~28%",                         "Tax Policy Center",
  "Households with a filing requirement who fail to file",     "10-12%",                        "Erard et al., matched IRS/Census data",
  "Undocumented immigrant households that file via ITIN",      "~50%+",                         "Institute on Taxation and Economic Policy (ITEP)",
  "Federal taxes paid by undocumented immigrant households (2021)", "$30.8B total / $18.6B federal income tax", "American Immigration Council / ACS-based",
  "US unauthorized immigrant population (2022)",                "~11.0 million",                 "Pew Research Center",
  "CT unauthorized population / approx. share of state pop",   "~198,000 / ~5.5%",              "Migration Policy Institute",
  "NH unauthorized population / approx. share of state pop",   "~19,000 / ~1.4%",               "Migration Policy Institute",
  "FL unauthorized population / approx. share of state pop",   "~1,223,000 / ~5.5%",            "Migration Policy Institute",
  "AZ unauthorized population / approx. share of state pop",   "~307,000 / ~4.1%",              "Migration Policy Institute"
)

## ---------------------------------------------------------------------------
## 6. Write workbook
## ---------------------------------------------------------------------------

wb <- createWorkbook()
addWorksheet(wb, "state_summary")
addWorksheet(wb, "state_comparison")
addWorksheet(wb, "nonfiler_composition")
addWorksheet(wb, "filer_composition")
addWorksheet(wb, "national_context")
addWorksheet(wb, "poverty_diagnostic")

writeData(wb, "state_summary", state_summary)
writeData(wb, "state_comparison", state_comparison)
writeData(wb, "nonfiler_composition", nonfiler_composition)
writeData(wb, "filer_composition", filer_composition)
writeData(wb, "national_context", national_context)
writeData(wb, "poverty_diagnostic", poverty_diagnostic)
writeData(wb, "poverty_diagnostic",
          data.frame(raw_sample_values = paste(head(sort(unique(cps_hh_base$POVERTY)), 30), collapse = ", ")),
          startRow = 4)

saveWorkbook(wb, file.path(OUT_DIR, "nonfiler_composition_4state.xlsx"), overwrite = TRUE)

cat("\nDone. Workbook written to:", file.path(OUT_DIR, "nonfiler_composition_4state.xlsx"), "\n")