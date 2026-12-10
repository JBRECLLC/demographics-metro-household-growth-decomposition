## =====================================================================
## hh_growth_decomposition_99metros.R
##
## Purpose:
##   Total Household Growth = Domestic HH Moves (net) + International HH
##   Moves (net) + Local Plug (within-metro HH growth)
##
##   This script builds the first two components and solves for the
##   third as the residual, for every metro in top_metro_list.xlsx
##   (currently 131; "99metros" in the file name is left over from an
##   earlier stage), 2011-2025 where data allows.
##   Run acs_hhsize_99metros.R, acs_headship_99metros.R and
##   state_nonfiler_bias_adjustment.R first.
##
## FINAL OUTPUT:
##   hh_growth_decomposition_99metros_final_output.xlsx (written next to
##   the main workbook), and the matching "Final Output" tabs at the
##   front of the main workbook. One row per metro and year: total
##   household growth and its three components. Nothing else.
##   Every other tab in the main workbook is QA/QC or comparison work.
##
## HOW THIS SCRIPT IS ORGANIZED -- each section header is tagged:
##   [CORE]        Feeds the final numbers. Sections 1-7b, 8, 9.
##   [COMPARISON]  Alternative-method side-by-sides for review only;
##                 they do NOT feed the final numbers. Sections 7d, 7e.
##   [QA/QC]       Data-quality flags and review lists; they do NOT
##                 change any number. Sections 10-14a.
##   [OUTPUT]      Writes the workbooks. Section 15.
##   Skipping every [COMPARISON] and [QA/QC] section leaves the final
##   numbers unchanged.
##
## Components:
##   1. Domestic HH moves = PEP domestic net migration (persons) /
##      weighted avg household size, bias-corrected for tax non-filers.
##      Same methodology as the Melissa vs. PEP project.
##   2. International HH moves = international net migration
##      (persons; Census PEP for 2011-2019, JBREC-adjusted for
##      2020-2025 -- see the note at PEP_INM_PATH below) x headship rate among recent immigrants (RELATE==1
##      share, weighted by PERWT, among foreign-born people with YRSUSA1 0-1,
##      i.e. in the U.S. less than two years).
##   3. Local Plug = Total HH Growth (from households.xlsx,
##      HHChg field) MINUS the two components above. The only unknown
##      once 1 and 2 are computed, so it's solved algebraically, not
##      measured directly.
##
## Metro resolution: built from county_to_msa_key.xlsx (JBREC_Special/
## MDivision/MSA), resolving every metro (including all asterisked
## ones) to its FULL underlying MSA(s) -- the same proven approach used
## in the earlier Melissa vs. PEP project. Note: the raw PEP files' own
## JBREC_Custom column only covers 2 of the 16 asterisked metros in this
## list (Chicago and Raleigh-Durham) -- it is NOT used for resolution.
## =====================================================================

library(dplyr)
library(tidyr)
library(purrr)
library(readxl)
library(openxlsx)

## ---------------------------------------------------------------------
## 1. CONFIG  [CORE]
## ---------------------------------------------------------------------

## Paths are relative to the project root -- open the .Rproj first.
if (!dir.exists("inputs")) stop("Can't find the inputs folder. Open metro-household-growth-decomposition.Rproj (or setwd() to the repo root) and rerun.")
INPUT_DIR  <- "inputs"
OUTPUT_DIR <- "outputs"

## Written by state_nonfiler_bias_adjustment.R (run it first).
NONFILER_PATH <- file.path(OUTPUT_DIR, "state_nonfiler_bias_adjustment.xlsx")
CROSSWALK_PATH <- file.path(INPUT_DIR, "county_to_msa_key.xlsx")

PEP_DNM_PATH   <- file.path(INPUT_DIR, "Census_PEP_DNM.xlsx")
## NOTE: despite the file name, the 2020-2025 international migration
## figures in this file are NOT Census PEP as published -- they were
## adjusted to match JBREC immigration estimates in a separate file before
## being loaded here. That adjustment is not done in this script; the
## values are read as given. 2011-2019 are unadjusted Census PEP.
PEP_INM_PATH   <- file.path(INPUT_DIR, "Census_PEP_INM.xlsx")
TOP_METRO_PATH <- file.path(INPUT_DIR, "top_metro_list.xlsx")
#HOUSEHOLDS_PATH <- file.path(INPUT_DIR, "households.xlsx")
HHSIZE_PATH    <- file.path(OUTPUT_DIR, "metro_mover_avg_hhsize_99metros.xlsx")
HEADSHIP_PATH  <- file.path(OUTPUT_DIR, "metro_headship_rate_99metros.xlsx")

#OUTPUT_XLSX <- file.path(OUTPUT_DIR, "hh_growth_decomposition_99metros.xlsx")

## Overridable config: the values below are the production defaults.
## When this script is run directly, they're used as-is. When it's
## run from run_hh_input_comparison.R, that script sets these
## first and the defaults are skipped, so alternate runs write to
## their own files instead of overwriting production output.
## inherits = FALSE means only a value set for *this* run counts, not a
## leftover object sitting in your global environment.
if (!exists("HOUSEHOLDS_PATH", inherits = FALSE)) HOUSEHOLDS_PATH <- file.path(INPUT_DIR, "households.xlsx")
if (!exists("OUTPUT_XLSX",     inherits = FALSE)) OUTPUT_XLSX     <- file.path(OUTPUT_DIR, "hh_growth_decomposition_99metros.xlsx")
## Clean final-output workbook (growth + 3 components only). Named off
## OUTPUT_XLSX so alternate runs from run_hh_input_comparison.R get their
## own copy instead of overwriting the production one.
FINAL_XLSX <- sub("\\.xlsx$", "_final_output.xlsx", OUTPUT_XLSX)
cat("Households input:", HOUSEHOLDS_PATH, "\n")


YEARS <- 2011:2025

STATIC_WEIGHT_YEAR <- 2023

## ---------------------------------------------------------------------
## 2. STATIC FIPS STATE CODE -> STATE NAME LOOKUP  [CORE]
## ---------------------------------------------------------------------

fips_state_lookup <- tibble::tribble(
  ~statecode, ~state_name,
  1,  "Alabama",           2,  "Alaska",              4,  "Arizona",
  5,  "Arkansas",          6,  "California",          8,  "Colorado",
  9,  "Connecticut",       10, "Delaware",            11, "District of Columbia",
  12, "Florida",           13, "Georgia",             15, "Hawaii",
  16, "Idaho",             17, "Illinois",            18, "Indiana",
  19, "Iowa",              20, "Kansas",              21, "Kentucky",
  22, "Louisiana",         23, "Maine",               24, "Maryland",
  25, "Massachusetts",     26, "Michigan",            27, "Minnesota",
  28, "Mississippi",       29, "Missouri",            30, "Montana",
  31, "Nebraska",          32, "Nevada",              33, "New Hampshire",
  34, "New Jersey",        35, "New Mexico",          36, "New York",
  37, "North Carolina",    38, "North Dakota",        39, "Ohio",
  40, "Oklahoma",          41, "Oregon",              42, "Pennsylvania",
  44, "Rhode Island",      45, "South Carolina",      46, "South Dakota",
  47, "Tennessee",         48, "Texas",               49, "Utah",
  50, "Vermont",           51, "Virginia",            53, "Washington",
  54, "West Virginia",     55, "Wisconsin",           56, "Wyoming"
)

## ---------------------------------------------------------------------
## 3. RESOLVE EACH METRO TO ITS FULL UNDERLYING MSA(S) + COUNTIES  [CORE]
## ---------------------------------------------------------------------
## A metro's Metrocode can be: a JBREC_Special combo code (combines
## multiple real MSAs, e.g. Raleigh-Durham), an MDivision code (a
## single metro division within one real MSA, e.g. every single-
## asterisk metro in your list), or already a real MSA code directly.

top_metro <- read_excel(TOP_METRO_PATH) %>% rename_with(tolower)

crosswalk <- read_excel(CROSSWALK_PATH) %>%
  rename_with(tolower) %>%
  mutate(
    jbrec_special = as.integer(jbrec_special),
    mdivision     = as.integer(mdivision),
    msa           = as.integer(msa),
    fips          = as.integer(fips),
    statecode     = as.integer(statecode)
  )

lookup_special   <- crosswalk %>% filter(!is.na(jbrec_special)) %>% distinct(metro_key = jbrec_special, msa)
lookup_mdivision <- crosswalk %>% filter(!is.na(mdivision))     %>% distinct(metro_key = mdivision, msa)
lookup_msa       <- crosswalk %>% distinct(msa) %>% mutate(metro_key = msa)

metro_cbsa_map <- bind_rows(lookup_special, lookup_mdivision, lookup_msa) %>%
  group_by(metro_key) %>%
  summarize(underlying_msas = list(unique(msa)), .groups = "drop")

metro_list <- top_metro %>%
  left_join(metro_cbsa_map, by = c("metrocode" = "metro_key"))

unresolved <- metro_list %>% filter(lengths(underlying_msas) == 0)
if (nrow(unresolved) > 0) {
  warning(nrow(unresolved), " metro(s) failed to resolve to any MSA -- see `unresolved`.")
  print(unresolved %>% select(metro, metrocode))
}

# metro_counties: this determines which counties actually feed into PEP
# domestic/international migration (section 4) and the state population
# weights (section 7). Built type-aware, DIRECTLY from the crosswalk's
# own row-level geography -- NOT by routing through underlying_msas --
# because for a Metropolitan Division, its "msa" value is the shared
# PARENT CBSA code (Divisions are, by definition, a sub-split of one
# CBSA). Resolving fips via msa for a division would silently pull in
# every county belonging to EVERY sibling division under that same
# parent -- e.g. Orange County and Los Angeles both roll up to the
# LA-Long Beach-Anaheim MSA, so going through "msa" gave both of them
# the full LA County + Orange County county set, which is why their
# PEP-derived domestic and international numbers were coming out
# byte-identical. PEP data is genuinely published at the county level,
# so -- unlike the ACS microdata / headship-rate side of this pipeline,
# where IPUMS's MET2023 variable truly cannot distinguish divisions --
# there is no reason PEP-derived MDivision metros need to share numbers.
# JBREC_Special combos still resolve via msa on purpose (merging whole
# MSAs together is the intended behavior there), and direct-MSA metros
# are unaffected either way.
resolve_metro_fips <- function(metrocode) {
  if (metrocode %in% crosswalk$mdivision) {
    crosswalk %>% filter(mdivision == metrocode) %>% pull(fips)
  } else if (metrocode %in% crosswalk$jbrec_special) {
    msas <- crosswalk %>% filter(jbrec_special == metrocode) %>% pull(msa) %>% unique()
    crosswalk %>% filter(msa %in% msas) %>% pull(fips)
  } else {
    crosswalk %>% filter(msa == metrocode) %>% pull(fips)
  }
}

metro_counties <- metro_list %>%
  select(metro, metrocode) %>%
  rowwise() %>%
  mutate(fips_list = list(resolve_metro_fips(metrocode))) %>%
  ungroup() %>%
  unnest(fips_list) %>%
  rename(fips = fips_list) %>%
  distinct(metro, metrocode, fips) %>%
  left_join(crosswalk %>% distinct(fips, statecode), by = "fips")

unresolved_counties <- metro_list %>%
  select(metro, metrocode) %>%
  anti_join(metro_counties %>% distinct(metro, metrocode), by = c("metro", "metrocode"))
if (nrow(unresolved_counties) > 0) {
  warning(nrow(unresolved_counties), " metro(s) resolved to an MSA but zero counties -- see `unresolved_counties`.")
  print(unresolved_counties)
}

## ---------------------------------------------------------------------
## 4. AGGREGATE DOMESTIC + INTERNATIONAL PEP MIGRATION TO METRO LEVEL  [CORE]
## ---------------------------------------------------------------------

read_pep_long <- function(path, value_prefix) {
  prefix_upper <- toupper(value_prefix)
  
  read_one_sheet <- function(sheet_name) {
    df <- read_excel(path, sheet = sheet_name) %>% rename_with(toupper)
    value_cols <- grep(paste0("^", prefix_upper), names(df), value = TRUE)
    df %>%
      mutate(fips = as.integer(FIPS)) %>%
      select(fips, all_of(value_cols)) %>%
      pivot_longer(-fips, names_to = "year", values_to = "value") %>%
      mutate(year = as.integer(gsub(prefix_upper, "", year)))
  }
  
  bind_rows(
    read_one_sheet("Census PEP data 2011-2020"),
    read_one_sheet("Census PEP data 2021-2025")
  ) %>%
    filter(year %in% YEARS) %>%
    distinct(fips, year, .keep_all = TRUE)
}

dnm_county <- read_pep_long(PEP_DNM_PATH, "domesticmig") %>% rename(pep_dnm_county = value)
inm_county <- read_pep_long(PEP_INM_PATH, "internationalmig") %>% rename(pep_inm_county = value)

metro_migration <- metro_counties %>%
  select(metro, metrocode, fips) %>%
  inner_join(dnm_county, by = "fips") %>%
  inner_join(inm_county, by = c("fips", "year")) %>%
  group_by(metro, metrocode, year) %>%
  summarize(
    pep_dnm = sum(pep_dnm_county, na.rm = TRUE),
    pep_inm = sum(pep_inm_county, na.rm = TRUE),
    .groups = "drop"
  )

## ---------------------------------------------------------------------
## 5. WEIGHTED AVG HOUSEHOLD SIZE PER METRO/YEAR, WITH SUBSTITUTION  [CORE]
## ---------------------------------------------------------------------

hh_in  <- read_excel(HHSIZE_PATH, sheet = "In-migrants")  %>% rename_with(tolower)
hh_out <- read_excel(HHSIZE_PATH, sheet = "Out-migrants") %>% rename_with(tolower)

safe_weighted_avg <- function(val_in, wt_in, val_out, wt_out) {
  vals <- c(val_in, val_out)
  wts  <- c(wt_in, wt_out)
  ok <- !is.na(vals) & !is.na(wts) & wts > 0
  if (!any(ok)) return(NA_real_)
  sum(vals[ok] * wts[ok]) / sum(wts[ok])
}

hh_combined <- full_join(
  hh_in  %>% select(metrocode, year, n_persons_in  = n_persons_est, hhsize_in  = avg_hhsize, n_obs_in  = n_obs),
  hh_out %>% select(metrocode, year, n_persons_out = n_persons_est, hhsize_out = avg_hhsize, n_obs_out = n_obs),
  by = c("metrocode", "year")
) %>%
  rowwise() %>%
  mutate(
    weighted_hhsize = safe_weighted_avg(hhsize_in, n_persons_in, hhsize_out, n_persons_out),
    n_obs_total = sum(n_obs_in, n_obs_out, na.rm = TRUE)
  ) %>%
  ungroup() %>%
  select(metrocode, year, weighted_hhsize, n_obs_total)

hh_grid <- expand_grid(metrocode = metro_list$metrocode, year = YEARS) %>%
  left_join(hh_combined, by = c("metrocode", "year")) %>%
  group_by(metrocode) %>%
  mutate(
    # Genuinely zero (or missing) raw observations THIS specific year --
    # computed before any 2011/2020/2025 substitution touches the value,
    # so it reflects the true underlying data gap for that year, not
    # whatever got borrowed in from elsewhere. Distinct from low_n_flag
    # below, which also fires for a real-but-thin sample (e.g. n=45);
    # this one only fires when there was nothing at all. Some metros
    # (e.g. Greeley) have this for a contiguous block of early years and
    # then perfectly good data from 2022 on -- a metro geography/vintage
    # gap, not a sample-size problem, so it gets its own flag rather
    # than being folded into "no metro-level data ever" (section 7b),
    # which only fires when EVERY year is like this.
    # Excludes 2011/2020/2025 -- those three years have no raw ACS data
    # for ANY metro (that's the whole reason the substitution logic
    # above exists), so flagging them here would fire universally and
    # tell us nothing metro-specific. Only 2012-2024 are genuinely
    # independent years worth flagging on a per-metro basis.
    hhsize_zero_metro_sample_this_year = year %in% 2012:2024 & (is.na(n_obs_total) | n_obs_total == 0),
    weighted_hhsize = case_when(
      year == 2011 & is.na(weighted_hhsize) ~ weighted_hhsize[year == 2012],
      year == 2020 & is.na(weighted_hhsize) ~ mean(c(weighted_hhsize[year == 2019], weighted_hhsize[year == 2021]), na.rm = TRUE),
      year == 2025 & is.na(weighted_hhsize) ~ weighted_hhsize[year == 2024],
      TRUE ~ weighted_hhsize
    ),
    # Same "effective source year" logic as headship -- a substituted
    # year inherits its reliability from whichever year it borrowed from.
    n_obs_effective = case_when(
      year == 2011 ~ n_obs_total[year == 2012],
      year == 2020 ~ pmin(n_obs_total[year == 2019], n_obs_total[year == 2021], na.rm = TRUE),
      year == 2025 ~ n_obs_total[year == 2024],
      TRUE ~ n_obs_total
    )
  ) %>%
  ungroup() %>%
  mutate(low_n_flag = is.na(n_obs_effective) | n_obs_effective < 100)

## ---------------------------------------------------------------------
## 6. HEADSHIP RATE PER METRO/YEAR, WITH SUBSTITUTION  [CORE]
## ---------------------------------------------------------------------
## The state-level fallback (for low-N metro-years) needs
## state_pop_by_metro, built in section 7 below -- so this section
## builds the metro-level series with normal 2011/2020/2025
## substitution, and carries n_obs/low_n_flag through; the actual
## fallback substitution happens in section 7b, after the state
## weighting is available.

headship_raw <- read_excel(HEADSHIP_PATH, sheet = "Headship Rate") %>% rename_with(tolower)

headship_grid <- expand_grid(metrocode = metro_list$metrocode, year = YEARS) %>%
  left_join(headship_raw %>% select(metrocode, year, headship_rate, n_obs), by = c("metrocode", "year")) %>%
  group_by(metrocode) %>%
  mutate(
    # Same per-year "genuinely zero, not just thin" flag as household
    # size above -- see the comment there for why this is a separate
    # flag from low_n_flag and from the metro-level "ever" flags.
    # Same exclusion as the household-size version above.
    headship_zero_metro_sample_this_year = year %in% 2012:2024 & (is.na(n_obs) | n_obs == 0),
    headship_rate = case_when(
      year == 2011 & is.na(headship_rate) ~ headship_rate[year == 2012],
      year == 2020 & is.na(headship_rate) ~ mean(c(headship_rate[year == 2019], headship_rate[year == 2021]), na.rm = TRUE),
      year == 2025 & is.na(headship_rate) ~ headship_rate[year == 2024],
      TRUE ~ headship_rate
    ),
    # n_obs used to judge reliability -- for substituted years, this is
    # whichever SOURCE year's sample the substitution actually borrowed
    # from (the smaller of the two, for 2020's average of two years),
    # so a thin source year still gets flagged even after substitution,
    # rather than conflating "no direct data this year" with "the real
    # sample was just small."
    n_obs_effective = case_when(
      year == 2011 ~ n_obs[year == 2012],
      year == 2020 ~ pmin(n_obs[year == 2019], n_obs[year == 2021], na.rm = TRUE),
      year == 2025 ~ n_obs[year == 2024],
      TRUE ~ n_obs
    )
  ) %>%
  ungroup() %>%
  mutate(low_n_flag = is.na(n_obs_effective) | n_obs_effective < 100)

## ---------------------------------------------------------------------
## 7. STATIC, POPULATION-WEIGHTED STATE NON-FILER FACTORS PER METRO  [CORE]
## ---------------------------------------------------------------------

pep_pop_sheet <- if (STATIC_WEIGHT_YEAR <= 2020) "Census PEP data 2011-2020" else "Census PEP data 2021-2025"
pop_col <- paste0("popestimate", STATIC_WEIGHT_YEAR)

county_pop <- read_excel(PEP_DNM_PATH, sheet = pep_pop_sheet) %>%
  rename_with(tolower) %>%
  select(fips, pop = all_of(pop_col)) %>%
  mutate(fips = as.integer(fips))

# One row per state, averaged over ASEC years, ratio already trimmed to
# [0.70, 1.30]. Renamed to the column names the rest of this script uses.
nonfiler <- read_excel(NONFILER_PATH, sheet = "summary") %>%
  transmute(state,
            non_filer_pct = avg_pct_of_total_hhs,
            non_filer_mobility_ratio_trimmed = avg_mobility_ratio_trimmed)

state_pop_by_metro <- metro_counties %>%
  inner_join(county_pop, by = "fips") %>%
  filter(!is.na(pop)) %>%
  group_by(metrocode, statecode) %>%
  summarize(pop = sum(pop, na.rm = TRUE), .groups = "drop") %>%
  group_by(metrocode) %>%
  mutate(pop_share = pop / sum(pop)) %>%
  ungroup() %>%
  left_join(fips_state_lookup, by = "statecode") %>%
  left_join(nonfiler, by = c("state_name" = "state"))

unmatched_states <- state_pop_by_metro %>% filter(is.na(non_filer_pct))
if (nrow(unmatched_states) > 0) {
  warning(nrow(unmatched_states), " metro-state rows failed to match a non-filer record -- check `unmatched_states`.")
}

weighted_metro_nonfiler <- state_pop_by_metro %>%
  filter(!is.na(non_filer_pct)) %>%
  group_by(metrocode) %>%
  summarize(
    non_filer_pct_w  = sum(pop_share * non_filer_pct) / sum(pop_share),
    mobility_ratio_w = sum(pop_share * non_filer_mobility_ratio_trimmed) / sum(pop_share),
    .groups = "drop"
  )

## ---------------------------------------------------------------------
## 7b. [CORE] BASE-CASE METHODOLOGY: METRO'S OWN 3-YEAR ROLLING AVERAGE, OR THE
## STATE'S, DECIDED ONCE PER METRO -- FOR BOTH HEADSHIP AND HOUSEHOLD SIZE
## ---------------------------------------------------------------------
## This replaced a per-year fallback (thin this year -> borrow the state
## number just for this year, otherwise use the metro's own raw
## single-year value) with a single whole-series decision per metro:
##
##   - If a metro's headship sample is NEVER thin (n_obs >= 100) in any
##     year 2012-2024, it uses its OWN 3-year rolling pooled average for
##     every year 2011-2025 -- for BOTH headship rate and household
##     size.
##   - If it's thin in even one of those years, it uses the STATE's
##     3-year rolling pooled average for every year -- again for BOTH
##     headship rate and household size, even if that metro's own
##     household-size sample happened to be fine on its own. One
##     classification, based on headship specifically, applied
##     consistently to both components so a metro doesn't end up on
##     "its own data" for one piece and "the state's" for the other.
##   - No more flipping year to year within a metro -- and no more
##     comparing 2011/2020/2025 independently, since (per section 6/7a
##     above) those three years mechanically inherit whichever
##     flag/sample their donor year (2012, min(2019,2021), or 2024) already
##     has -- checking them again would never change the answer, so the
##     classification only looks at years 2012-2024, where every value is
##     independently measured.
##
## The "state's 3-year rolling average" is built by rolling each
## constituent STATE's own series first, THEN population-weight blending
## across a metro's states (using the same weights as the non-filer
## correction above) -- not the other way around. Rolling first keeps
## each state's own thin/reliable years distinguishable going into the
## blend; blending single years first and then rolling the already-blended
## series would lose that.
##
## Both series (metro-level and state-level) still get the same
## 2011/2020/2025 fill as before this change -- that happens in
## headship_grid/hh_grid (section 6/5) and headship_state_grid/
## hhsize_state_grid (built below) before any rolling happens, so it's
## already "baked in" to every rolling window that touches those years.

## IMPORTANT: 2011/2020/2025 are deliberately EXCLUDED from the rolling
## calculation itself, not just clipped at the edge of it. An earlier
## version of this function included them in the window (clipping an
## out-of-range window back onto the nearest in-range year), which
## seemed like it would make 2011 equal to 2012 and 2025 equal to 2024
## -- but it didn't, because the FILLED 2011 value (itself already a
## copy of 2012's raw single-year number) got counted as a separate,
## duplicated window member alongside 2012's own value, while 2012's
## OWN window still pulled in 2013. The result: 2011 quietly collapsed
## to 2012's raw value while 2012 itself became a blend of 2012 and
## 2013 -- close, but not equal, in a way that had no good
## justification once you noticed it.
##
## This version rolls ONLY across the genuinely independent core years
## (2012-2024), clipping at THOSE boundaries instead, and then assigns
## 2011/2020/2025 as an explicit final step -- a direct copy of 2012's
## rolled result, the average of 2019's and 2021's rolled results, and
## a direct copy of 2024's rolled result, respectively. That's a small
## wrapper around the core rolling logic, not a change to the rolling
## math itself, and it makes 2011 == 2012 and 2025 == 2024 exactly, by
## construction, the way you'd actually expect.
compute_rolling_3yr <- function(df, value_col, weight_col, core_years = 2012:2024) {
  core <- df %>% filter(year %in% core_years) %>% arrange(year)
  core_yrs <- core$year
  min_core <- min(core_yrs)
  max_core <- max(core_yrs)
  rolled_core <- vapply(core_yrs, function(y) {
    # Every year uses a genuine, fully-populated, evenly-weighted 3-year
    # centered window -- no padding, no shrinking. At the two edges of
    # the core range (2012 and 2024, given the default core_years), a
    # window truly centered on that year would need a neighbor outside
    # the core (2011 or 2025), so instead this borrows the window
    # centered on the NEAREST year that has one: 2012 uses the same
    # [2012,2013,2014] window as 2013 itself, and 2024 uses the same
    # [2022,2023,2024] window as 2023 itself. That also means 2011
    # (copied from 2012, see below) and 2012 end up identical to 2013's
    # value, and 2025 (copied from 2024) ends up identical to 2023's --
    # every year in the output is grounded in a real, full 3-year
    # average, never a 2-year stand-in or a duplicated single year.
    y_effective <- if (y == min_core) min_core + 1 else if (y == max_core) max_core - 1 else y
    window_years <- c(y_effective - 1, y_effective, y_effective + 1)
    sub <- tibble(year = window_years) %>% left_join(core, by = "year")
    num <- sum(sub[[value_col]] * sub[[weight_col]], na.rm = TRUE)
    den <- sum(sub[[weight_col]], na.rm = TRUE)
    # Guards the 0/0 case (a metro/state-year with literally no usable
    # observations anywhere in its rolling window) so it resolves to a
    # clean NA rather than NaN, which Excel would otherwise display as
    # the confusing #NUM! error.
    if (den == 0 || is.na(den)) NA_real_ else num / den
  }, numeric(1))
  
  full_years <- df %>% arrange(year) %>% pull(year)
  out <- tibble(year = core_yrs, rolled = rolled_core)
  r2012 <- out$rolled[out$year == 2012]
  r2019 <- out$rolled[out$year == 2019]
  r2021 <- out$rolled[out$year == 2021]
  r2024 <- out$rolled[out$year == 2024]
  
  tibble(year = full_years) %>%
    left_join(out, by = "year") %>%
    mutate(rolled = case_when(
      year == 2011 ~ r2012,
      year == 2020 ~ mean(c(r2019, r2021), na.rm = TRUE),
      year == 2025 ~ r2024,
      TRUE ~ rolled
    )) %>%
    pull(rolled)
}

## --- Metro-level rolling 3-year averages (the "own data" branch) ---
headship_metro_rolling <- headship_grid %>%
  group_by(metrocode) %>%
  group_modify(~ tibble(year = .x$year, headship_rate_metro_rolling = compute_rolling_3yr(.x, "headship_rate", "n_obs_effective"))) %>%
  ungroup()

hhsize_metro_rolling <- hh_grid %>%
  group_by(metrocode) %>%
  group_modify(~ tibble(year = .x$year, hhsize_metro_rolling = compute_rolling_3yr(.x, "weighted_hhsize", "n_obs_effective"))) %>%
  ungroup()

## --- State-level series, gap-filled the same way as the metro level ---
headship_state_raw <- read_excel(HEADSHIP_PATH, sheet = "Headship Rate - State") %>%
  rename_with(tolower) %>%
  mutate(statefip = as.integer(statefip))

# Defensive: the state-level rolling average needs a weight column the
# same way the metro-level one uses n_obs. If this sheet doesn't have
# an n_obs column (unlike the metro-level "Headship Rate" sheet, which
# does), fall back to equal weighting across years rather than erroring
# out -- every year counts the same in the rolling average instead of
# being weighted by sample reliability, which is a reasonable fallback
# but not as precise. Worth confirming whether the real sheet has this
# column; if it does, this branch never triggers.
if (!"n_obs" %in% names(headship_state_raw)) {
  warning("'Headship Rate - State' sheet has no n_obs column -- state-level rolling averages will use equal weighting across years instead of sample-size weighting.")
  headship_state_raw$n_obs <- 1
}

headship_state_grid <- expand_grid(statefip = unique(headship_state_raw$statefip), year = YEARS) %>%
  left_join(headship_state_raw %>% select(statefip, year, headship_rate, n_obs), by = c("statefip", "year")) %>%
  group_by(statefip) %>%
  mutate(
    headship_rate = case_when(
      year == 2011 & is.na(headship_rate) ~ headship_rate[year == 2012],
      year == 2020 & is.na(headship_rate) ~ mean(c(headship_rate[year == 2019], headship_rate[year == 2021]), na.rm = TRUE),
      year == 2025 & is.na(headship_rate) ~ headship_rate[year == 2024],
      TRUE ~ headship_rate
    ),
    n_obs = case_when(
      year == 2011 ~ n_obs[year == 2012],
      year == 2020 ~ pmin(n_obs[year == 2019], n_obs[year == 2021], na.rm = TRUE),
      year == 2025 ~ n_obs[year == 2024],
      TRUE ~ n_obs
    )
  ) %>%
  ungroup()

hhsize_in_state  <- read_excel(HHSIZE_PATH, sheet = "In-migrants - State")  %>%
  rename_with(tolower) %>% mutate(statefip = as.integer(statefip))
hhsize_out_state <- read_excel(HHSIZE_PATH, sheet = "Out-migrants - State") %>%
  rename_with(tolower) %>% mutate(statefip = as.integer(statefip))

# Same defensive fallback as the headship state sheet above -- the
# original version of this pipeline never referenced n_obs from these
# two sheets at all, so it's not confirmed they have it. Equal
# weighting across years if it's missing, rather than erroring out.
if (!"n_obs" %in% names(hhsize_in_state))  { warning("'In-migrants - State' sheet has no n_obs column -- using equal weighting."); hhsize_in_state$n_obs <- 1 }
if (!"n_obs" %in% names(hhsize_out_state)) { warning("'Out-migrants - State' sheet has no n_obs column -- using equal weighting."); hhsize_out_state$n_obs <- 1 }

hhsize_state_combined <- full_join(
  hhsize_in_state  %>% select(statefip, year, n_persons_in  = n_persons_est, hhsize_in  = avg_hhsize, n_obs_in  = n_obs),
  hhsize_out_state %>% select(statefip, year, n_persons_out = n_persons_est, hhsize_out = avg_hhsize, n_obs_out = n_obs),
  by = c("statefip", "year")
) %>%
  rowwise() %>%
  mutate(
    hhsize_state = safe_weighted_avg(hhsize_in, n_persons_in, hhsize_out, n_persons_out),
    n_obs = sum(n_obs_in, n_obs_out, na.rm = TRUE)
  ) %>%
  ungroup() %>%
  select(statefip, year, hhsize_state, n_obs)

hhsize_state_grid <- expand_grid(statefip = unique(hhsize_state_combined$statefip), year = YEARS) %>%
  left_join(hhsize_state_combined, by = c("statefip", "year")) %>%
  group_by(statefip) %>%
  mutate(
    hhsize_state = case_when(
      year == 2011 & is.na(hhsize_state) ~ hhsize_state[year == 2012],
      year == 2020 & is.na(hhsize_state) ~ mean(c(hhsize_state[year == 2019], hhsize_state[year == 2021]), na.rm = TRUE),
      year == 2025 & is.na(hhsize_state) ~ hhsize_state[year == 2024],
      TRUE ~ hhsize_state
    ),
    n_obs = case_when(
      year == 2011 ~ n_obs[year == 2012],
      year == 2020 ~ pmin(n_obs[year == 2019], n_obs[year == 2021], na.rm = TRUE),
      year == 2025 ~ n_obs[year == 2024],
      TRUE ~ n_obs
    )
  ) %>%
  ungroup()

## --- Roll EACH state's own series first (Option A), then blend across
## a metro's constituent states using the existing population weights ---
headship_state_rolling <- headship_state_grid %>%
  group_by(statefip) %>%
  group_modify(~ tibble(year = .x$year, headship_rate_state_rolling = compute_rolling_3yr(.x, "headship_rate", "n_obs"))) %>%
  ungroup()

hhsize_state_rolling <- hhsize_state_grid %>%
  group_by(statefip) %>%
  group_modify(~ tibble(year = .x$year, hhsize_state_rolling = compute_rolling_3yr(.x, "hhsize_state", "n_obs"))) %>%
  ungroup()

# Deliberately joining on state only (not year) -- state_pop_by_metro has
# one row per (metro, state) with no year, so this intentionally expands
# each metro-state pair across every year in the rolled state series,
# before collapsing back down to one blended value per (metro, year) in
# the summarize() below. If your dplyr version warns about a
# many-to-many join here, that's expected, not a bug.
headship_state_blend_rolling <- state_pop_by_metro %>%
  select(metrocode, statecode, pop_share) %>%
  left_join(headship_state_rolling %>% rename(statecode = statefip), by = "statecode", relationship = "many-to-many") %>%
  filter(!is.na(headship_rate_state_rolling)) %>%
  group_by(metrocode, year) %>%
  summarize(headship_rate_state_blend_rolling = sum(pop_share * headship_rate_state_rolling) / sum(pop_share), .groups = "drop")

hhsize_state_blend_rolling <- state_pop_by_metro %>%
  select(metrocode, statecode, pop_share) %>%
  left_join(hhsize_state_rolling %>% rename(statecode = statefip), by = "statecode", relationship = "many-to-many") %>%
  filter(!is.na(hhsize_state_rolling)) %>%
  group_by(metrocode, year) %>%
  summarize(hhsize_state_blend_rolling = sum(pop_share * hhsize_state_rolling) / sum(pop_share), .groups = "drop")

## --- Per-metro classification: ever thin on headship, 2012-2024 only ---
## (2011/2020/2025 excluded deliberately -- see note above, they can
## never disagree with their donor year.)
metro_headship_classification <- headship_grid %>%
  filter(year >= 2012, year <= 2024) %>%
  group_by(metrocode) %>%
  summarize(headship_ever_thin = any(low_n_flag), .groups = "drop")

## --- "No metro-level data at all, ever" flags -- a stronger, distinct
## condition from "thin in some years": some metros' ACS pull comes back
## completely empty every year (e.g. Killeen), which isn't a sample-size
## problem so much as this metro effectively has no usable data of its
## own for this series at all. Checked against the truly raw source
## data, before any 2011/2020/2025 filling.
metro_no_headship_data_ever <- headship_raw %>%
  group_by(metrocode) %>%
  summarize(no_metro_level_headship_data_ever = all(is.na(n_obs) | n_obs == 0), .groups = "drop")

metro_no_hhsize_data_ever <- hh_combined %>%
  group_by(metrocode) %>%
  summarize(no_metro_level_hhsize_data_ever = all(is.na(n_obs_total) | n_obs_total == 0), .groups = "drop")

## --- Assemble the final base-case headship_rate and weighted_hhsize ---
## Both gated on the SAME headship_ever_thin classification, per the
## consistency requirement -- a metro is never "own data" for one
## component and "state data" for the other.
headship_grid <- headship_grid %>%
  left_join(headship_metro_rolling, by = c("metrocode", "year")) %>%
  left_join(headship_state_blend_rolling, by = c("metrocode", "year")) %>%
  left_join(metro_headship_classification, by = "metrocode") %>%
  left_join(metro_no_headship_data_ever, by = "metrocode") %>%
  mutate(
    headship_state_fallback_used = headship_ever_thin,
    headship_rate = if_else(headship_ever_thin, headship_rate_state_blend_rolling, headship_rate_metro_rolling)
  ) %>%
  rename(headship_low_n_flag = low_n_flag) %>%
  select(metrocode, year, headship_rate, headship_low_n_flag, headship_state_fallback_used,
         no_metro_level_headship_data_ever, headship_zero_metro_sample_this_year)

hh_grid <- hh_grid %>%
  left_join(hhsize_metro_rolling, by = c("metrocode", "year")) %>%
  left_join(hhsize_state_blend_rolling, by = c("metrocode", "year")) %>%
  left_join(metro_headship_classification, by = "metrocode") %>%
  left_join(metro_no_hhsize_data_ever, by = "metrocode") %>%
  mutate(
    hhsize_state_fallback_used = headship_ever_thin,
    weighted_hhsize = if_else(headship_ever_thin, hhsize_state_blend_rolling, hhsize_metro_rolling)
  ) %>%
  rename(hhsize_low_n_flag = low_n_flag) %>%
  select(metrocode, year, weighted_hhsize, hhsize_low_n_flag, hhsize_state_fallback_used,
         no_metro_level_hhsize_data_ever, hhsize_zero_metro_sample_this_year)

## ---------------------------------------------------------------------
## 7d. [COMPARISON] HEADSHIP RATE OPTIONS (comparison tab -- does not feed the rest
## of the pipeline; Option 2 below is what section 8 onward actually
## uses, unchanged)
## ---------------------------------------------------------------------
## Four ways of estimating a metro's recent-immigrant headship rate,
## side by side, purely for comparison:
##
## Option 1: raw single-year metro value, reported as-is even when
##   thin -- no substitution, no state fallback.
## Option 2: what the pipeline currently uses -- metro value, with
##   2011/2020/2025 substitution and state-level fallback for thin
##   years (section 6/7b above, unchanged).
## Option 3: one flat, n_obs-weighted average across years 2012-2024
##   for that metro (deliberately excludes 2011 and 2025, since those
##   are themselves already carried-forward/back proxies at the metro
##   level, not independent observations), applied identically to
##   every year 2011-2025.
## Option 4: a centered 3-year rolling, n_obs-weighted average
##   (year-1, year, year+1) across the full 2011-2025 span. At the
##   series edges, where a full 3-year window isn't available, the
##   missing side is filled with the closest available year rather
##   than shrinking the window.
##
## "n_obs-weighted average" here is mathematically identical to
## recombining the underlying survey records across those years and
## computing one rate from the pooled sample -- true as long as
## headship_rate is a simple proportion (count / n_obs). That's the
## best approximation available without re-running the raw ACS extract
## (acs_headship_99metros.R), and matches the same pooling logic
## already used elsewhere in this project (e.g. the non-filer
## composition work) to stabilize a rare subgroup's rate.

# Re-derives the same 2011/2020/2025 substitution as section 6, applied
# fresh here so this comparison tab has its own n_obs to use as pooling
# weights (headship_grid above drops n_obs_effective once it reaches
# its final form).
headship_opts_base <- expand_grid(metrocode = metro_list$metrocode, year = YEARS) %>%
  left_join(headship_raw %>% select(metrocode, year, headship_rate, n_obs), by = c("metrocode", "year")) %>%
  group_by(metrocode) %>%
  mutate(
    headship_rate_filled = case_when(
      year == 2011 & is.na(headship_rate) ~ headship_rate[year == 2012],
      year == 2020 & is.na(headship_rate) ~ mean(c(headship_rate[year == 2019], headship_rate[year == 2021]), na.rm = TRUE),
      year == 2025 & is.na(headship_rate) ~ headship_rate[year == 2024],
      TRUE ~ headship_rate
    ),
    n_obs_filled = case_when(
      year == 2011 ~ n_obs[year == 2012],
      year == 2020 ~ pmin(n_obs[year == 2019], n_obs[year == 2021], na.rm = TRUE),
      year == 2025 ~ n_obs[year == 2024],
      TRUE ~ n_obs
    )
  ) %>%
  ungroup()

headship_opt1 <- headship_raw %>%
  select(metrocode, year, headship_opt1_raw_metro = headship_rate, n_obs_opt1 = n_obs)

headship_opt2 <- headship_grid %>%
  select(metrocode, year, headship_opt2_current = headship_rate,
         headship_opt2_low_n_flag = headship_low_n_flag,
         headship_opt2_state_fallback_used = headship_state_fallback_used)

headship_opt3_by_metro <- headship_opts_base %>%
  filter(year >= 2012, year <= 2024, !is.na(headship_rate_filled), !is.na(n_obs_filled)) %>%
  group_by(metrocode) %>%
  summarize(
    headship_opt3_flat_pooled = sum(headship_rate_filled * n_obs_filled) / sum(n_obs_filled),
    n_obs_opt3_total_2012_2024 = sum(n_obs_filled),
    .groups = "drop"
  )

headship_opt3 <- expand_grid(metrocode = metro_list$metrocode, year = YEARS) %>%
  left_join(headship_opt3_by_metro, by = "metrocode")

## Reuses the general-purpose compute_rolling_3yr(df, value_col,
## weight_col) defined in section 7b above -- no need for a separate
## copy here.
headship_opt4 <- headship_opts_base %>%
  group_by(metrocode) %>%
  group_modify(~ tibble(year = .x$year, headship_opt4_rolling_3yr_pooled = compute_rolling_3yr(.x, "headship_rate_filled", "n_obs_filled"))) %>%
  ungroup()

## Includes net_international_migration_persons (the PEP international
## migration total each option's rate would be multiplied against) and
## the resulting implied international household moves under each
## option, so the four methods can be compared directly in household
## terms, not just as a bare rate.
##
## Also includes a fifth reference point: the flat, national "rule of
## thumb" Claude used for Charlotte (per John's forked email thread),
## which assumed 3.40 persons per household for new international
## arrivals -- a single generic number, not metro-specific, applied the
## same way to every metro regardless of its actual immigrant
## population. Converting that to a headship rate (1 / 3.40 = 0.294118,
## since headship_rate x population = households formed is the same
## relationship as population / persons_per_household) gives a directly
## comparable number to our own metro-specific rates, and multiplying it
## against each metro's own PEP international total shows in household
## terms how much Claude's generic assumption would have over- or
## understated new-immigrant household formation here, metro by metro.
CLAUDE_CHARLOTTE_PERSONS_PER_HOUSEHOLD_INTERNATIONAL <- 3.40
claude_charlotte_implied_headship_rate <- 1 / CLAUDE_CHARLOTTE_PERSONS_PER_HOUSEHOLD_INTERNATIONAL

headship_options <- headship_opt1 %>%
  left_join(headship_opt2, by = c("metrocode", "year")) %>%
  left_join(headship_opt3 %>% select(metrocode, year, headship_opt3_flat_pooled), by = c("metrocode", "year")) %>%
  left_join(headship_opt4, by = c("metrocode", "year")) %>%
  left_join(metro_migration %>% select(metrocode, year, pep_inm), by = c("metrocode", "year")) %>%
  left_join(metro_list %>% select(metro, metrocode), by = "metrocode") %>%
  mutate(
    implied_international_household_moves_option1 = pep_inm * headship_opt1_raw_metro,
    implied_international_household_moves_option2 = pep_inm * headship_opt2_current,
    implied_international_household_moves_option3 = pep_inm * headship_opt3_flat_pooled,
    implied_international_household_moves_option4 = pep_inm * headship_opt4_rolling_3yr_pooled,
    new_immigrant_headship_rate_claude_charlotte_national_rule_of_thumb = claude_charlotte_implied_headship_rate,
    implied_international_household_moves_claude_charlotte_method = pep_inm * claude_charlotte_implied_headship_rate,
    headship_rate_difference_current_method_vs_claude_charlotte = headship_opt2_current - claude_charlotte_implied_headship_rate,
    household_count_difference_current_method_vs_claude_charlotte =
      implied_international_household_moves_option2 - (pep_inm * claude_charlotte_implied_headship_rate),
    household_count_pct_difference_current_method_vs_claude_charlotte =
      (implied_international_household_moves_option2 - (pep_inm * claude_charlotte_implied_headship_rate)) /
      (pep_inm * claude_charlotte_implied_headship_rate)
  ) %>%
  select(
    metro, metro_code = metrocode, year,
    net_international_migration_persons = pep_inm,
    new_immigrant_headship_rate_option1_single_year_metro = headship_opt1_raw_metro,
    sample_size_option1 = n_obs_opt1,
    implied_international_household_moves_option1,
    new_immigrant_headship_rate_option2_current_method = headship_opt2_current,
    thin_sample_flag_option2 = headship_opt2_low_n_flag,
    state_fallback_used_option2 = headship_opt2_state_fallback_used,
    implied_international_household_moves_option2,
    new_immigrant_headship_rate_option3_pooled_average_2012_2024 = headship_opt3_flat_pooled,
    implied_international_household_moves_option3,
    new_immigrant_headship_rate_option4_pooled_3yr_rolling_average = headship_opt4_rolling_3yr_pooled,
    implied_international_household_moves_option4,
    new_immigrant_headship_rate_claude_charlotte_national_rule_of_thumb,
    implied_international_household_moves_claude_charlotte_method,
    headship_rate_difference_current_method_vs_claude_charlotte,
    household_count_difference_current_method_vs_claude_charlotte,
    household_count_pct_difference_current_method_vs_claude_charlotte
  ) %>%
  arrange(metro, year)

## ---------------------------------------------------------------------
## 7e. [COMPARISON] HOUSEHOLD SIZE OPTIONS (comparison tab -- does not feed the rest
## of the pipeline; Option 2 below is what section 8 onward actually
## uses, unchanged)
## ---------------------------------------------------------------------
## Same idea as the headship rate options above, applied to the mover
## household-size number that converts domestic migration of PEOPLE
## into domestic migration of HOUSEHOLDS. The mechanics are the mirror
## image of headship: domestic_hh_moves = pep_dnm / weighted_hhsize
## (dividing population by household size), where international is
## pep_inm x headship_rate (multiplying population by a rate) -- so a
## SMALLER household size implies MORE households from the same
## population, the opposite direction from headship. Same four options:
##
## Option 1: raw single-year metro value, reported as-is even when
##   thin -- no substitution, no state fallback.
## Option 2: what the pipeline currently uses -- metro value, with
##   2011/2020/2025 substitution and state-level fallback for thin
##   years (section 5/7a above, unchanged).
## Option 3: one flat, n_obs-weighted average across years 2012-2024
##   for that metro, applied identically to every year 2011-2025.
## Option 4: a centered 3-year rolling, n_obs-weighted average, edges
##   filled with the closest available year.
##
## Also includes the flat, national rule of thumb Claude used for
## Charlotte's domestic migrants specifically: 2.45 persons per
## household -- a different constant than the 3.40 used for
## international, reflecting Claude's own assumption that domestic
## movers (largely native-born) run smaller households on average than
## new international arrivals. Unlike the headship comparison, no
## rate-inversion is needed here -- both our weighted_hhsize and
## Claude's 2.45 are already in the same "persons per household" units,
## so they're directly comparable, and both divide into the metro's
## PEP domestic migration total the same way.

CLAUDE_CHARLOTTE_PERSONS_PER_HOUSEHOLD_DOMESTIC <- 2.45

hhsize_opts_base <- expand_grid(metrocode = metro_list$metrocode, year = YEARS) %>%
  left_join(hh_combined %>% select(metrocode, year, weighted_hhsize, n_obs_total), by = c("metrocode", "year")) %>%
  group_by(metrocode) %>%
  mutate(
    hhsize_filled = case_when(
      year == 2011 & is.na(weighted_hhsize) ~ weighted_hhsize[year == 2012],
      year == 2020 & is.na(weighted_hhsize) ~ mean(c(weighted_hhsize[year == 2019], weighted_hhsize[year == 2021]), na.rm = TRUE),
      year == 2025 & is.na(weighted_hhsize) ~ weighted_hhsize[year == 2024],
      TRUE ~ weighted_hhsize
    ),
    n_obs_filled = case_when(
      year == 2011 ~ n_obs_total[year == 2012],
      year == 2020 ~ pmin(n_obs_total[year == 2019], n_obs_total[year == 2021], na.rm = TRUE),
      year == 2025 ~ n_obs_total[year == 2024],
      TRUE ~ n_obs_total
    )
  ) %>%
  ungroup()

hhsize_opt1 <- hh_combined %>%
  select(metrocode, year, hhsize_opt1_raw_metro = weighted_hhsize, n_obs_opt1 = n_obs_total)

hhsize_opt2 <- hh_grid %>%
  select(metrocode, year, hhsize_opt2_current = weighted_hhsize,
         hhsize_opt2_low_n_flag = hhsize_low_n_flag,
         hhsize_opt2_state_fallback_used = hhsize_state_fallback_used)

hhsize_opt3_by_metro <- hhsize_opts_base %>%
  filter(year >= 2012, year <= 2024, !is.na(hhsize_filled), !is.na(n_obs_filled)) %>%
  group_by(metrocode) %>%
  summarize(
    hhsize_opt3_flat_pooled = sum(hhsize_filled * n_obs_filled) / sum(n_obs_filled),
    n_obs_opt3_total_2012_2024 = sum(n_obs_filled),
    .groups = "drop"
  )

hhsize_opt3 <- expand_grid(metrocode = metro_list$metrocode, year = YEARS) %>%
  left_join(hhsize_opt3_by_metro, by = "metrocode")

## Reuses the general-purpose compute_rolling_3yr(df, value_col,
## weight_col) defined in section 7b above -- no need for a separate
## copy here.
hhsize_opt4 <- hhsize_opts_base %>%
  group_by(metrocode) %>%
  group_modify(~ tibble(year = .x$year, hhsize_opt4_rolling_3yr_pooled = compute_rolling_3yr(.x, "hhsize_filled", "n_obs_filled"))) %>%
  ungroup()

household_size_options <- hhsize_opt1 %>%
  left_join(hhsize_opt2, by = c("metrocode", "year")) %>%
  left_join(hhsize_opt3 %>% select(metrocode, year, hhsize_opt3_flat_pooled), by = c("metrocode", "year")) %>%
  left_join(hhsize_opt4, by = c("metrocode", "year")) %>%
  left_join(metro_migration %>% select(metrocode, year, pep_dnm), by = c("metrocode", "year")) %>%
  left_join(metro_list %>% select(metro, metrocode), by = "metrocode") %>%
  mutate(
    implied_domestic_household_moves_option1 = pep_dnm / hhsize_opt1_raw_metro,
    implied_domestic_household_moves_option2 = pep_dnm / hhsize_opt2_current,
    implied_domestic_household_moves_option3 = pep_dnm / hhsize_opt3_flat_pooled,
    implied_domestic_household_moves_option4 = pep_dnm / hhsize_opt4_rolling_3yr_pooled,
    average_mover_household_size_claude_charlotte_national_rule_of_thumb = CLAUDE_CHARLOTTE_PERSONS_PER_HOUSEHOLD_DOMESTIC,
    implied_domestic_household_moves_claude_charlotte_method = pep_dnm / CLAUDE_CHARLOTTE_PERSONS_PER_HOUSEHOLD_DOMESTIC,
    household_size_difference_current_method_vs_claude_charlotte = hhsize_opt2_current - CLAUDE_CHARLOTTE_PERSONS_PER_HOUSEHOLD_DOMESTIC,
    household_count_difference_current_method_vs_claude_charlotte =
      implied_domestic_household_moves_option2 - (pep_dnm / CLAUDE_CHARLOTTE_PERSONS_PER_HOUSEHOLD_DOMESTIC),
    household_count_pct_difference_current_method_vs_claude_charlotte =
      (implied_domestic_household_moves_option2 - (pep_dnm / CLAUDE_CHARLOTTE_PERSONS_PER_HOUSEHOLD_DOMESTIC)) /
      (pep_dnm / CLAUDE_CHARLOTTE_PERSONS_PER_HOUSEHOLD_DOMESTIC)
  ) %>%
  select(
    metro, metro_code = metrocode, year,
    net_domestic_migration_persons = pep_dnm,
    average_mover_household_size_option1_single_year_metro = hhsize_opt1_raw_metro,
    sample_size_option1 = n_obs_opt1,
    implied_domestic_household_moves_option1,
    average_mover_household_size_option2_current_method = hhsize_opt2_current,
    thin_sample_flag_option2 = hhsize_opt2_low_n_flag,
    state_fallback_used_option2 = hhsize_opt2_state_fallback_used,
    implied_domestic_household_moves_option2,
    average_mover_household_size_option3_pooled_average_2012_2024 = hhsize_opt3_flat_pooled,
    implied_domestic_household_moves_option3,
    average_mover_household_size_option4_pooled_3yr_rolling_average = hhsize_opt4_rolling_3yr_pooled,
    implied_domestic_household_moves_option4,
    average_mover_household_size_claude_charlotte_national_rule_of_thumb,
    implied_domestic_household_moves_claude_charlotte_method,
    household_size_difference_current_method_vs_claude_charlotte,
    household_count_difference_current_method_vs_claude_charlotte,
    household_count_pct_difference_current_method_vs_claude_charlotte
  ) %>%
  arrange(metro, year)

## ---------------------------------------------------------------------
## 8. DOMESTIC + INTERNATIONAL HOUSEHOLD MOVES  [CORE]
## ---------------------------------------------------------------------

hh_moves <- metro_migration %>%
  left_join(hh_grid, by = c("metrocode", "year")) %>%
  left_join(headship_grid, by = c("metrocode", "year")) %>%
  left_join(weighted_metro_nonfiler, by = "metrocode") %>%
  mutate(
    domestic_hh_moves_raw = pep_dnm / weighted_hhsize,
    domestic_hh_moves_bias_corrected =
      (non_filer_pct_w * domestic_hh_moves_raw * mobility_ratio_w) +
      ((1 - non_filer_pct_w) * domestic_hh_moves_raw),
    international_hh_moves = pep_inm * headship_rate
  )

## ---------------------------------------------------------------------
## 9. TOTAL HOUSEHOLD GROWTH (from households.xlsx) + SOLVE FOR RESIDUAL  [CORE]
## `decomposition` (built below) holds every number in the final output;
## everything after this section is QA/QC, review lists, or output.
## ---------------------------------------------------------------------

households_raw <- read_excel(HOUSEHOLDS_PATH, sheet = "households") %>%
  rename_with(tolower) %>%
  filter(rectype == "A", metrocode %in% metro_list$metrocode, year %in% YEARS) %>%
  select(metrocode, year, total_hh_growth = hhchg, households_level = households) %>%
  mutate(total_hh_growth = as.numeric(total_hh_growth), households_level = as.numeric(households_level))

decomposition <- hh_moves %>%
  left_join(households_raw, by = c("metrocode", "year")) %>%
  mutate(
    within_metro_hh_growth = total_hh_growth - domestic_hh_moves_bias_corrected - international_hh_moves
  ) %>%
  select(metro, metrocode, year, pep_dnm, pep_inm, weighted_hhsize,
         hhsize_low_n_flag, hhsize_state_fallback_used, no_metro_level_hhsize_data_ever, hhsize_zero_metro_sample_this_year,
         headship_rate, headship_low_n_flag, headship_state_fallback_used, no_metro_level_headship_data_ever, headship_zero_metro_sample_this_year,
         non_filer_pct_w, mobility_ratio_w,
         domestic_hh_moves_raw, domestic_hh_moves_bias_corrected, international_hh_moves,
         total_hh_growth, within_metro_hh_growth, households_level) %>%
  arrange(metro, year)

print(decomposition, n = Inf)

## ---------------------------------------------------------------------
## 10. QA/QC THRESHOLDS  [QA/QC]
## ---------------------------------------------------------------------
## Every tunable knob for the flags below lives here, in one place, so
## they can be adjusted without hunting through the logic that uses them.

HEADSHIP_VOLATILITY_THRESHOLD_PP   <- 0.08   # 8 percentage points YoY
HEADSHIP_IMPLAUSIBLE_LOW           <- 0.05
HEADSHIP_IMPLAUSIBLE_HIGH          <- 0.45
KNOWN_ANOMALY_YEARS                <- c(2021, 2022)
MAGNITUDE_BAND_PCT_OF_HOUSEHOLDS   <- 0.05   # 5% of households_level
IDENTITY_CHECK_TOLERANCE           <- 1      # households; should be ~0 always
COMPONENT_DOMINANCE_THRESHOLD      <- 0.90
HOUSEHOLDS_LEVEL_DISCONTINUITY_PCT <- 0.08   # 8% YoY
ROLLUP_DOMESTIC_SKEW_THRESHOLD     <- 0.60
ROLLUP_INTERNATIONAL_YOY_THRESHOLD <- 0.50

## ---------------------------------------------------------------------
## 11. QA/QC FLAGS (metro-year level)  [QA/QC]
## ---------------------------------------------------------------------
## Three tiers:
##  - Input flags: something about the underlying ACS/CPS/PEP data itself
##    looks thin, volatile, or structurally proxied.
##  - Output flags: something about the computed components looks
##    implausible on its own terms (magnitude, sign behavior, identity).
##  Each flag carries a severity: Critical (should basically never fire;
##  signals a real bug), Warning (needs a human look), Note
##  (informational -- a known limitation, not necessarily wrong).

# Shared-geography flag: metros whose underlying MSA set (from metro_list,
# built in section 3) is identical to another metro's will show identical
# PEP-derived domestic/international components -- the LA/Orange County
# pattern. Uses metro_list directly; no re-derivation needed.
metro_signatures <- metro_list %>%
  mutate(msa_signature = vapply(underlying_msas, function(x) paste(sort(x), collapse = ","), character(1))) %>%
  select(metro, metrocode, msa_signature)

shared_geography_signatures <- metro_signatures %>%
  filter(msa_signature != "") %>%
  count(msa_signature) %>%
  filter(n > 1) %>%
  pull(msa_signature)

shared_geography_metrocodes <- metro_signatures %>%
  filter(msa_signature %in% shared_geography_signatures) %>%
  pull(metrocode)

## ---------------------------------------------------------------------
## 11a. [QA/QC] YEAR-SPECIFIC ANOMALY FLAGS: 2021 AND 2011/2012, RELATIVE TO EACH
## METRO'S OWN HISTORY
## ---------------------------------------------------------------------
## Two known-risky years get their own check, because the existing
## flags above (magnitude vs. households_level, sign-flip, etc.) judge
## a metro-year against a fixed rule -- they don't ask "does this look
## like a normal year FOR THIS METRO SPECIFICALLY." 2021 inherited real
## Census data-quality problems (the COVID-era "blended base" and the
## six states with a confirmed Post-Enumeration Survey undercount); 2011
## and 2012 sit right at the 2010-Census benchmark reset, where the
## switch from projected to actual Census counts can look like a
## migration spike or drop that isn't real. Neither is something a
## flat threshold can catch well, since a normal year for a huge metro
## can dwarf an anomalous year for a small one.
##
## The check: for each metro and each component (domestic, international,
## Local Plug, and total household growth), compute that metro's own
## mean and standard deviation across a clean reference period (2013-2019
## and 2022-2024 -- deliberately excluding 2011, 2012, 2020, 2021, and
## 2025, so the baseline isn't contaminated by the very years being
## judged, or by 2020's own well-known gap). Flag a year for a metro if
## ANY component sits more than ANOMALY_ZSCORE_THRESHOLD_WARNING standard
## deviations from that metro's own reference-period average. This is
## intentionally a "go look at this" flag, not a "this is definitely
## wrong" verdict -- manual review decides what to do with each hit.
##
## Two tiers, not one: checked against the real 131-metro distribution,
## a single fixed cutoff doesn't separate genuine standouts from normal
## noise well. At 2.0, most metros (53% for 2021, 68% for 2011/2012)
## get flagged -- not a review list. At 3.0, it's a more reasonable ~25-
## 30%, but there's still a long, smooth tail down from the most extreme
## cases (e.g. San Francisco's 2021 Local Plug swing, z=8.94) into much
## more marginal ones (Wilmington, NC, z=2.4-2.7) with no sharp natural
## break in between. Splitting into two tiers -- Critical above 5.0
## (the small handful of truly extreme cases) and Warning above 3.0 (a
## wider, lower-urgency list) -- mirrors how every other flag in this
## pipeline already distinguishes severity, and keeps the "definitely
## look at this" list short even though the full "maybe, if you have
## time" list stays longer.

ANOMALY_YEAR_REFERENCE_EXCLUDED <- c(2011, 2012, 2020, 2021, 2025)
ANOMALY_ZSCORE_THRESHOLD_WARNING <- 3.0
ANOMALY_ZSCORE_THRESHOLD_CRITICAL <- 5.0

compute_metro_history_zscore <- function(df) {
  ref <- df %>% filter(!year %in% ANOMALY_YEAR_REFERENCE_EXCLUDED)
  out <- df %>% select(metrocode, year)
  for (col in c("domestic_hh_moves_bias_corrected", "international_hh_moves",
                "within_metro_hh_growth", "total_hh_growth")) {
    mu <- mean(ref[[col]], na.rm = TRUE)
    sigma <- sd(ref[[col]], na.rm = TRUE)
    out[[paste0(col, "_zscore")]] <- if (is.na(sigma) || sigma == 0) {
      rep(NA_real_, nrow(df))
    } else {
      (df[[col]] - mu) / sigma
    }
  }
  out
}

year_anomaly_zscores <- decomposition %>%
  arrange(metro, year) %>%
  group_by(metro) %>%
  group_modify(~ compute_metro_history_zscore(.x)) %>%
  ungroup() %>%
  rowwise() %>%
  mutate(
    max_abs_zscore_vs_own_history = {
      zs <- c(domestic_hh_moves_bias_corrected_zscore, international_hh_moves_zscore,
              within_metro_hh_growth_zscore, total_hh_growth_zscore)
      zs <- zs[!is.na(zs)]
      if (length(zs) == 0) NA_real_ else max(abs(zs))
    }
  ) %>%
  ungroup() %>%
  mutate(
    flag_2021_anomaly_vs_own_history = year == 2021 & !is.na(max_abs_zscore_vs_own_history) & max_abs_zscore_vs_own_history > ANOMALY_ZSCORE_THRESHOLD_WARNING,
    flag_2011_2012_anomaly_vs_own_history = year %in% c(2011, 2012) & !is.na(max_abs_zscore_vs_own_history) & max_abs_zscore_vs_own_history > ANOMALY_ZSCORE_THRESHOLD_WARNING,
    flag_2021_extreme_anomaly_vs_own_history = year == 2021 & !is.na(max_abs_zscore_vs_own_history) & max_abs_zscore_vs_own_history > ANOMALY_ZSCORE_THRESHOLD_CRITICAL,
    flag_2011_2012_extreme_anomaly_vs_own_history = year %in% c(2011, 2012) & !is.na(max_abs_zscore_vs_own_history) & max_abs_zscore_vs_own_history > ANOMALY_ZSCORE_THRESHOLD_CRITICAL
  ) %>%
  select(metro, metrocode, year,
         domestic_hh_moves_bias_corrected_zscore, international_hh_moves_zscore,
         within_metro_hh_growth_zscore, total_hh_growth_zscore, max_abs_zscore_vs_own_history,
         flag_2021_anomaly_vs_own_history, flag_2011_2012_anomaly_vs_own_history,
         flag_2021_extreme_anomaly_vs_own_history, flag_2011_2012_extreme_anomaly_vs_own_history)

## ---------------------------------------------------------------------
## 11b. [QA/QC] "OFFSET SWING" CHECK: WHICH YEAR TO START, AND WHICH METROS TO
## REVIEW BEFORE PUBLISHING
## ---------------------------------------------------------------------
## The z-score check above compares a year's LEVEL to a metro's own
## history, which misses a problem that shows up in the SPLIT between
## components rather than in any one level -- e.g. Phoenix and Las
## Vegas 2011 -> 2012, where domestic jumps by ~12,000 / ~7,400 while the
## Local Plug falls by almost exactly the same amount and total growth
## barely moves. Because the Local Plug is defined as the residual
## (total - domestic - international), any shift in the PEP inputs that
## the household total doesn't also reflect lands in the plug with the
## opposite sign, so the plug acts as a canary for the inputs.
##
## The check, for each metro and each year-over-year transition:
##   - take the change in the PEP inputs (two versions: domestic alone,
##     and domestic + international) and the change in the Local Plug
##   - "cancellation" = how completely those two changes offset each
##     other (1 = perfect offset, 0 = same direction). Flag only above
##     SWING_CANCEL_MIN.
##   - "size" = the smaller of the two changes, divided by that metro's
##     own typical (median) size of the same quantity across years, so a
##     big metro's normal swings don't read as unusual.
##   - drop swings that CONTINUE in the same direction the following
##     year (a multi-year transition like Chicago 2022-2023, not a
##     break). The final year can't be confirmed either way, so it is
##     treated as not continuing.
## It is a screening tool: it says where the inputs and the plug moved
## against each other, not which side is wrong.
##
## It feeds two decisions:
##   1. Start year -- if the transition INTO year t (2012-2014) is a
##      swing, year t-1 is out of line with the years that follow, so
##      the series should start no earlier than t. suggested_start_year
##      is the last such t (or 2011 if none).
##   2. Publish review -- any swing at or above SWING_REVIEW_MIN_SIZE
##      inside the window (after the suggested start year), negative
##      household growth inside the window, or an extreme 2021 outlier
##      from 11a puts the metro on a short list for manual review. It
##      is deliberately a "look at these" list, not a verdict.
##
## Thresholds were set against the real 131-metro output: at 4x the
## recent-year flags hit 12-24 metros per year (too many, and they
## include real post-2021 shifts like Chicago's); at 8x the in-window
## list is ~16 metros, which together with negative growth is roughly 23
## metros in total.

SWING_CANCEL_MIN <- 0.8
SWING_EARLY_YEARS <- 2012:2014
SWING_EARLY_MIN_SIZE <- 4
SWING_REVIEW_MIN_SIZE <- 8
SWING_PERSISTENCE_LAST_YEAR <- 2024

compute_offset_swing_size <- function(df) {
  df <- df %>% arrange(year)
  dom  <- df$domestic_hh_moves_bias_corrected
  intl <- df$international_hh_moves
  plug <- df$within_metro_hh_growth
  yrs  <- df$year
  dlag <- function(x) c(NA_real_, diff(x))
  d_plug <- dlag(plug)
  d_plug_next <- c(d_plug[-1], NA_real_)
  continues <- !is.na(d_plug_next) & (yrs + 1 <= SWING_PERSISTENCE_LAST_YEAR) &
    (d_plug * d_plug_next > 0) & (abs(d_plug_next) >= 0.25 * abs(d_plug))
  continues[is.na(continues)] <- FALSE
  one_version <- function(d_inputs) {
    cancel <- 1 - abs(d_inputs + d_plug) / pmax(abs(d_inputs) + abs(d_plug), 1e-9)
    size_raw <- pmin(abs(d_inputs), abs(d_plug))
    typical <- max(median(size_raw, na.rm = TRUE), 1)
    out <- ifelse(!is.na(cancel) & cancel > SWING_CANCEL_MIN & !continues, size_raw / typical, 0)
    out[is.na(out)] <- 0
    out
  }
  tibble(year = df$year,
         offset_swing_size = pmax(one_version(dlag(dom)), one_version(dlag(dom + intl))))
}

offset_swing_by_year <- decomposition %>%
  arrange(metro, year) %>%
  group_by(metro) %>%
  group_modify(~ compute_offset_swing_size(.x)) %>%
  ungroup()

suggested_start_by_metro <- offset_swing_by_year %>%
  group_by(metro) %>%
  summarize(
    suggested_start_year = {
      e <- year[year %in% SWING_EARLY_YEARS & offset_swing_size >= SWING_EARLY_MIN_SIZE]
      if (length(e) == 0) 2011L else as.integer(max(e))
    },
    .groups = "drop"
  )

decomposition_qa_full <- decomposition %>%
  left_join(year_anomaly_zscores, by = c("metro", "metrocode", "year")) %>%
  left_join(offset_swing_by_year, by = c("metro", "year")) %>%
  left_join(suggested_start_by_metro, by = "metro") %>%
  mutate(
    flag_early_offset_swing = year %in% SWING_EARLY_YEARS & offset_swing_size >= SWING_EARLY_MIN_SIZE,
    severity_early_offset_swing = if_else(flag_early_offset_swing, "Note", NA_character_),
    flag_offset_swing_in_window = year > suggested_start_year & offset_swing_size >= SWING_REVIEW_MIN_SIZE,
    severity_offset_swing_in_window = if_else(flag_offset_swing_in_window, "Warning", NA_character_)
  ) %>%
  mutate(
    # Two-tier severity: Critical if it clears the extreme bar, Warning
    # if it clears the ordinary bar but not the extreme one. The
    # "extreme" flags below are really just this same check reported
    # under a stricter cutoff -- not a separate computation -- so they
    # can't disagree with the severity assigned here.
    severity_2021_anomaly_vs_own_history = case_when(
      flag_2021_extreme_anomaly_vs_own_history ~ "Critical",
      flag_2021_anomaly_vs_own_history ~ "Warning",
      TRUE ~ NA_character_
    ),
    severity_2011_2012_anomaly_vs_own_history = case_when(
      flag_2011_2012_extreme_anomaly_vs_own_history ~ "Critical",
      flag_2011_2012_anomaly_vs_own_history ~ "Warning",
      TRUE ~ NA_character_
    )
  ) %>%
  arrange(metro, year) %>%
  group_by(metro) %>%
  mutate(
    ## --- Input flags -----------------------------------------------------
    flag_thin_headship = headship_low_n_flag,
    severity_thin_headship = case_when(
      !headship_low_n_flag ~ NA_character_,
      headship_low_n_flag & headship_state_fallback_used ~ "Note",
      TRUE ~ "Warning"
    ),
    
    flag_thin_hhsize = hhsize_low_n_flag,
    severity_thin_hhsize = case_when(
      !hhsize_low_n_flag ~ NA_character_,
      hhsize_low_n_flag & hhsize_state_fallback_used ~ "Note",
      TRUE ~ "Warning"
    ),
    
    # Distinct from (and stronger than) the thin-sample flags above: this
    # metro's own ACS pull comes back with literally zero usable
    # observations in EVERY year, not just thin in some -- e.g. Killeen.
    # Every year for this metro is riding entirely on the state-level
    # series with no metro-level grounding at all, ever.
    flag_no_headship_data_ever = no_metro_level_headship_data_ever,
    severity_no_headship_data_ever = if_else(flag_no_headship_data_ever, "Critical", NA_character_),
    
    flag_no_hhsize_data_ever = no_metro_level_hhsize_data_ever,
    severity_no_hhsize_data_ever = if_else(flag_no_hhsize_data_ever, "Critical", NA_character_),
    
    # Per-year version of the two flags above: fires for a specific
    # year with genuinely zero observations, regardless of whether the
    # metro has good data in other years (e.g. Greeley: nothing
    # 2011-2021, solid samples 2022-2024 -- doesn't qualify for the
    # "ever" flags above since it's not EVERY year, but each affected
    # year still deserves its own flag).
    flag_zero_headship_sample_this_year = headship_zero_metro_sample_this_year,
    severity_zero_headship_sample_this_year = if_else(flag_zero_headship_sample_this_year, "Warning", NA_character_),
    
    flag_zero_hhsize_sample_this_year = hhsize_zero_metro_sample_this_year,
    severity_zero_hhsize_sample_this_year = if_else(flag_zero_hhsize_sample_this_year, "Warning", NA_character_),
    
    # coalesce(..., FALSE) here and on the other lag()-based flags below:
    # a metro's first year has no prior year to compare against, so the
    # raw comparison evaluates to NA. NA is the right intermediate
    # value, but the wrong final one -- "nothing to compare" means "no
    # flip/jump detected," i.e. FALSE, not unknown/blank. Without this,
    # every metro's first year shows a blank cell here instead of
    # FALSE, which reads as differently-formatted rather than
    # deliberately-not-applicable.
    flag_headship_volatility = coalesce(abs(headship_rate - lag(headship_rate)) > HEADSHIP_VOLATILITY_THRESHOLD_PP, FALSE),
    severity_headship_volatility = if_else(flag_headship_volatility, "Warning", NA_character_),
    
    flag_headship_implausible = headship_rate < HEADSHIP_IMPLAUSIBLE_LOW | headship_rate > HEADSHIP_IMPLAUSIBLE_HIGH,
    severity_headship_implausible = if_else(flag_headship_implausible, "Warning", NA_character_),
    
    flag_known_anomaly_year = year %in% KNOWN_ANOMALY_YEARS,
    severity_known_anomaly_year = if_else(flag_known_anomaly_year, "Note", NA_character_),
    
    ## --- Output flags ------------------------------------------------------
    flag_magnitude_band = (abs(domestic_hh_moves_bias_corrected) > MAGNITUDE_BAND_PCT_OF_HOUSEHOLDS * households_level) |
      (abs(international_hh_moves)          > MAGNITUDE_BAND_PCT_OF_HOUSEHOLDS * households_level) |
      (abs(within_metro_hh_growth)           > MAGNITUDE_BAND_PCT_OF_HOUSEHOLDS * households_level),
    severity_magnitude_band = if_else(flag_magnitude_band, "Warning", NA_character_),
    
    flag_identity_check = abs(total_hh_growth - (domestic_hh_moves_bias_corrected + international_hh_moves + within_metro_hh_growth)) > IDENTITY_CHECK_TOLERANCE,
    severity_identity_check = if_else(flag_identity_check, "Critical", NA_character_),
    
    flag_sign_flip_domestic = coalesce(
      sign(domestic_hh_moves_bias_corrected) != sign(lag(domestic_hh_moves_bias_corrected)) &
        sign(lag(domestic_hh_moves_bias_corrected)) != sign(lag(domestic_hh_moves_bias_corrected, 2)),
      FALSE
    ),
    severity_sign_flip_domestic = if_else(flag_sign_flip_domestic, "Warning", NA_character_),
    
    flag_sign_flip_within = coalesce(
      sign(within_metro_hh_growth) != sign(lag(within_metro_hh_growth)) &
        sign(lag(within_metro_hh_growth)) != sign(lag(within_metro_hh_growth, 2)),
      FALSE
    ),
    severity_sign_flip_within = if_else(flag_sign_flip_within, "Warning", NA_character_),
    
    flag_component_dominance = {
      abs_sum <- abs(domestic_hh_moves_bias_corrected) + abs(international_hh_moves) + abs(within_metro_hh_growth)
      max_abs <- pmax(abs(domestic_hh_moves_bias_corrected), abs(international_hh_moves), abs(within_metro_hh_growth))
      !is.na(abs_sum) & abs_sum > 0 & (max_abs / abs_sum) > COMPONENT_DOMINANCE_THRESHOLD
    },
    severity_component_dominance = if_else(flag_component_dominance, "Note", NA_character_),
    
    flag_households_level_discontinuity = coalesce(abs(households_level / lag(households_level) - 1) > HOUSEHOLDS_LEVEL_DISCONTINUITY_PCT, FALSE),
    severity_households_level_discontinuity = if_else(flag_households_level_discontinuity, "Critical", NA_character_),
    
    # Not logically impossible the way e.g. the identity check failing
    # would be -- some metros genuinely do lose households in a given
    # year -- but it's uncommon enough, and different enough from
    # "normal" growth, that it's always worth a look rather than
    # assumed correct by default.
    flag_negative_household_growth = total_hh_growth < 0,
    severity_negative_household_growth = if_else(flag_negative_household_growth, "Warning", NA_character_)
  ) %>%
  ungroup() %>%
  mutate(
    flag_shared_geography = metrocode %in% shared_geography_metrocodes,
    severity_shared_geography = if_else(flag_shared_geography, "Note", NA_character_)
  )

# Roll every per-row flag/severity pair up into flag_count and max_severity,
# so the file supports both "filter on one specific rule" and "sort by
# total flags for a thumb-through pass" without extra formulas in Excel.
flag_cols <- grep("^flag_", names(decomposition_qa_full), value = TRUE)
severity_cols <- grep("^severity_", names(decomposition_qa_full), value = TRUE)
severity_rank <- c(Critical = 3, Warning = 2, Note = 1)

decomposition_qa_full <- decomposition_qa_full %>%
  rowwise() %>%
  mutate(
    flag_count = sum(c_across(all_of(flag_cols)), na.rm = TRUE),
    max_severity = {
      sev_vals <- c_across(all_of(severity_cols))
      sev_vals <- sev_vals[!is.na(sev_vals)]
      # "None" (not blank) when zero flags fired -- matches the
      # convention already used on the Metro Review Summary tab, so the
      # two tabs read consistently rather than one saying "None" and
      # the other just being empty.
      if (length(sev_vals) == 0) "None"
      else names(sort(severity_rank[sev_vals], decreasing = TRUE))[1]
    }
  ) %>%
  ungroup() %>%
  arrange(desc(flag_count), metro, year)

# The version that actually gets written to the Decomposition tab drops the
# severity_ columns (severity is implicit in max_severity + Flag Definitions);
# decomposition_qa_full (with severities intact) is kept around for the
# Metro Review Summary below, which needs to know severity per flag.
decomposition_qa <- decomposition_qa_full %>% select(-all_of(severity_cols))

## ---------------------------------------------------------------------
## 12. YEARLY NATIONAL ROLLUP (sum of all metros, per year)  [QA/QC]
## (Sums plus rollup-level flags for the Yearly Rollup tab. The clean
## all-metro totals in the final output are built separately in 15.)
## ---------------------------------------------------------------------

yearly_rollup <- decomposition %>%
  group_by(year) %>%
  summarize(
    n_metros = n_distinct(metro),
    total_pep_dnm = sum(pep_dnm, na.rm = TRUE),
    total_pep_inm = sum(pep_inm, na.rm = TRUE),
    total_domestic_hh_moves = sum(domestic_hh_moves_bias_corrected, na.rm = TRUE),
    total_international_hh_moves = sum(international_hh_moves, na.rm = TRUE),
    total_within_metro_hh_growth = sum(within_metro_hh_growth, na.rm = TRUE),
    total_hh_growth = sum(total_hh_growth, na.rm = TRUE),
    total_households_level = sum(households_level, na.rm = TRUE),
    .groups = "drop"
  ) %>%
  mutate(
    pct_domestic = total_domestic_hh_moves / total_hh_growth,
    pct_international = total_international_hh_moves / total_hh_growth,
    pct_within_metro = total_within_metro_hh_growth / total_hh_growth
  )

# Rollup-level QA flags: these look across all 99 metros within a year,
# not at any single metro-year -- folding Eric's "make sure the roll-ups
# make sense" ask directly into the roll-up tab itself.
domestic_skew_by_year <- decomposition %>%
  group_by(year) %>%
  summarize(
    sum_domestic = sum(domestic_hh_moves_bias_corrected, na.rm = TRUE),
    sum_abs_domestic = sum(abs(domestic_hh_moves_bias_corrected), na.rm = TRUE),
    .groups = "drop"
  ) %>%
  mutate(domestic_skew = abs(sum_domestic) / sum_abs_domestic)

yearly_rollup <- yearly_rollup %>%
  left_join(domestic_skew_by_year %>% select(year, domestic_skew), by = "year") %>%
  mutate(
    flag_domestic_skew = domestic_skew > ROLLUP_DOMESTIC_SKEW_THRESHOLD,
    # coalesce(..., FALSE): same first-year-has-no-lag reasoning as the
    # metro-level flags above -- 2011 has no prior year to compare
    # against, so this should read as FALSE (nothing to compare), not a
    # blank cell.
    flag_international_yoy_jump = coalesce(abs(total_international_hh_moves / lag(total_international_hh_moves) - 1) > ROLLUP_INTERNATIONAL_YOY_THRESHOLD, FALSE)
  ) %>%
  select(-domestic_skew) %>%
  arrange(year)

## ---------------------------------------------------------------------
## 13. FLAG DEFINITIONS (documentation tab)  [QA/QC]
## ---------------------------------------------------------------------
## Two versions of every explanation: a plain-language one (for a quick
## spin-through) and the technical rule/rationale (for when you need the
## exact threshold or the reasoning behind it).

flag_definitions <- tibble::tribble(
  ~flag_column, ~plain_label, ~plain_explanation, ~tier, ~severity, ~technical_rule, ~rationale,
  
  "flag_thin_headship", "Thin sample - headship",
  "Too few immigrant survey responses this year to trust the headship rate directly. In Metro Review Summary, this only counts as needing review if the pipeline's own state-level fallback couldn't cover it -- if the fallback was used, that's normal operation, not a problem.",
  "Input", "Warning/Note", "headship_low_n_flag == TRUE (n_obs_effective < 100)",
  "Flags a single individually-thin year. Note if this metro's whole series is already on the state-level branch (see headship_state_fallback_used, section 7b) -- that's the base case working as intended. Warning if this metro is on its own-data branch but this particular year was still thin -- the 3-year rolling average smooths it, but worth knowing about.",
  
  "flag_thin_hhsize", "Thin sample - household size",
  "Too few mover survey responses this year to trust the household-size number directly. Same treatment as headship above.",
  "Input", "Warning/Note", "hhsize_low_n_flag == TRUE (n_obs_effective < 100)",
  "Same logic and same threshold as the headship thin-sample flag above, applied to the mover household-size series. Note this metro's household-size branch (own data vs. state) is decided by the HEADSHIP classification, not its own -- see flag_no_hhsize_data_ever and section 7b for why.",
  
  "flag_no_headship_data_ever", "No metro-level headship data, ever",
  "This metro's own immigrant survey data comes back completely empty in every single year -- not just thin sometimes, but literally nothing to work with, ever (e.g. Killeen). Every year for this metro relies entirely on the state-level series.",
  "Input", "Critical", "ALL years' raw n_obs are 0 or missing, checked against the unfilled source data",
  "Distinct from (and more severe than) the ordinary thin-sample flag, which fires for individual thin years. This fires only when a metro has no usable metro-level observations at all across its whole history -- worth knowing since it means Options 1/3/4 in the Headship Rate Options tab are undefined for this metro (blank, not a real comparison point), and the metro is 100% reliant on the state-level series for headship rate by construction, not as an occasional fallback.",
  
  "flag_no_hhsize_data_ever", "No metro-level household-size data, ever",
  "Same idea as the headship version above, for the mover household-size series instead.",
  "Input", "Critical", "ALL years' raw n_obs_total are 0 or missing, checked against the unfilled source data",
  "Same reasoning as flag_no_headship_data_ever. A metro can have this flag independently of the headship version -- one series can be genuinely empty while the other has at least some data -- though in practice a metro this data-poor often shows both.",
  
  "flag_zero_headship_sample_this_year", "No metro-level headship data this specific year",
  "This one year has zero immigrant survey observations for this metro, even though other years might be fine. Different from the thin-sample flag (which also fires for a real-but-small sample, like 45 respondents) -- this fires only when there was nothing at all.",
  "Input", "Warning", "n_obs == 0 or missing, for this specific year, checked against the unfilled source data",
  "Catches metros like Greeley: no data 2011-2021, then solid samples (n=131-151) 2022-2024 onward -- most plausibly a metro-geography/PUMA-vintage resolution gap (see the note on the 2022 PUMA vintage change elsewhere in this pipeline's documentation) rather than a sample-size problem. Doesn't qualify for flag_no_headship_data_ever above since the metro isn't empty in EVERY year -- this flag exists specifically for the partial-gap case that one doesn't catch.",
  
  "flag_zero_hhsize_sample_this_year", "No metro-level household-size data this specific year",
  "Same idea as the headship version above, for the mover household-size series instead.",
  "Input", "Warning", "n_obs_total == 0 or missing, for this specific year, checked against the unfilled source data",
  "Same reasoning as flag_zero_headship_sample_this_year.",
  
  "flag_headship_volatility", "Headship jumped a lot",
  "Headship rate moved more than 8 points from last year -- bigger than the usual wobble.",
  "Input", "Warning", "|headship_rate - prior year| > 8 percentage points",
  "Typical year-over-year change in this pipeline's headship rate is ~2-3pp; a jump this large is usually sampling noise, not a real demographic shift.",
  
  "flag_headship_implausible", "Headship looks off",
  "Headship rate is under 5% or over 45% -- outside any realistic range.",
  "Input", "Warning", "headship_rate < 5% or > 45%",
  "Catches unit errors, mis-joins, or wrong-variable bugs feeding into the headship calculation.",
  
  "flag_known_anomaly_year", "Known messy year",
  "2021 or 2022 -- years with noisier Census/ACS data nationally. Not necessarily wrong here, just worth a second look if something else is also off.",
  "Input", "Note", "year %in% c(2021, 2022)",
  "2020 is already handled by substitution elsewhere in this pipeline; 2021-2022 are not, and both are known ACS/CPS data-quality years. Informational only.",
  
  "flag_shared_geography", "Shares data with another metro (headship rate only)",
  "This metro's headship rate is built from the same underlying IPUMS geography as another metro (like LA and Orange County), so that ONE input will look identical between them. Domestic and international migration are NOT affected by this (see section 3's county-level fix) -- as of that fix, only the headship rate still has this limitation.",
  "Input", "Note", "Metro's underlying MSA(s) identical to another metro's",
  "IPUMS's MET2023 variable, used for the ACS microdata behind the headship rate, genuinely cannot resolve below the parent MSA -- sibling Metropolitan Divisions will share the same headship_rate for this reason. Domestic and international migration use Census PEP data instead, which IS published at the true county level, so section 3 resolves MDivision metros to their own specific counties directly rather than through this shared MSA identification -- those two components are no longer affected by this limitation.",
  
  "flag_magnitude_band", "One piece looks too big",
  "Domestic, international, or local growth is unusually large relative to this metro's size.",
  "Output", "Warning", "Any component's |value| > 5% of the metro's households_level in one year",
  "Metro-scaled, not a flat national threshold -- a fixed unit cutoff either misses real problems in big metros or over-flags small ones. (Earlier versions of this pipeline excluded shared-geography metros from this check, back when a section 3 bug made their domestic/international components reflect the full parent MSA against their own smaller household base. That bug is fixed, so no exclusion is needed anymore.)",
  
  "flag_identity_check", "Math doesn't add up",
  "The three pieces (domestic + international + local) don't sum to the total. This should never happen -- if it fires, something's actually broken.",
  "Output", "Critical", "|total_hh_growth - (domestic + international + within-metro)| > 1",
  "Should be arithmetically impossible by construction (within-metro is defined as the residual). If this ever fires, it signals a join, scaling, or NA-propagation bug -- not a real-world finding.",
  
  "flag_sign_flip_domestic", "Flip-flopping (domestic)",
  "Domestic moves swung from positive to negative (or back) two years running -- often just noise, not a real reversal.",
  "Output", "Warning", "Sign flips in each of two consecutive year-over-year comparisons",
  "Usually noise rather than a real reversal in migration direction; worth a look if it recurs for the same metro.",
  
  "flag_sign_flip_within", "Flip-flopping (Local Plug)",
  "Same idea as above, for the Local Plug instead of domestic moves.",
  "Output", "Warning", "Sign flips in each of two consecutive year-over-year comparisons",
  "Same logic as the domestic sign-flip flag, applied to within_metro_hh_growth (the Local Plug).",
  
  "flag_component_dominance", "One piece doing all the work",
  "A single component is responsible for almost all of this metro's growth. Could be real, worth a glance either way.",
  "Output", "Note", "One component's |value| is >90% of the sum of all three components' |values|",
  "Could be real (e.g., Charlotte's 2024 international crossover was genuine) but worth a human look either way -- informational, not inherently a problem.",
  
  "flag_households_level_discontinuity", "Household count jumped oddly",
  "Total households in this metro jumped more than 8% in a single year -- no real metro grows that fast. Likely a data issue, not real growth.",
  "Output", "Critical", "|households_level year-over-year change| > 8%",
  "Same pattern as the 2021-2022 ACS PUMA-vintage geography break found in the local-formation validation work -- a discontinuity in the input series, not a real trend.",
  
  "flag_2021_anomaly_vs_own_history", "2021 looks off vs. this metro's own history",
  "One or more components in 2021 are well outside the range this specific metro normally shows in other years -- not compared to a fixed rule, but to itself.",
  "Output", "Warning", "Any of domestic/international/Local Plug/total is more than 3.0 standard deviations from this metro's own 2013-2019 & 2022-2024 average",
  "2021 inherited real Census data-quality issues: the COVID-era \"blended base\" methodology (2020 Census data couldn't be used the normal way), and a confirmed Post-Enumeration Survey undercount in six states (Arkansas, Tennessee, Mississippi, Florida, Illinois, Texas) with an overcount in eight others -- unlike 2010, which had no statistically significant state-level miscounts at all. If a flagged metro sits in one of the six undercounted states, that's a plausible, well-supported explanation, not a pipeline bug. This is a \"go look at this\" flag, not a verdict -- manual review decides what to do with each hit. Checked against the real 131-metro distribution: at a 2.0 cutoff, over half of all metros fired (not a usable review list), which is why the bar sits at 3.0.",
  
  "flag_2011_2012_anomaly_vs_own_history", "2011/2012 looks off vs. this metro's own history",
  "Same idea as the 2021 version above, applied to 2011 and 2012.",
  "Output", "Warning", "Any of domestic/international/Local Plug/total is more than 3.0 standard deviations from this metro's own 2013-2019 & 2022-2024 average",
  "2011 and 2012 sit right at the start of the 2010-Census-based PEP series -- the switch from the prior decade's projected population to the actual 2010 Census count can look like a migration spike or drop for a metro even though it's really just the estimate basis resetting. The 2010 Census itself checked out clean (no significant state-level over/undercounts, unlike 2020), so this is more a mechanical reset artifact than a data-quality problem the way 2021 is.",
  
  "flag_2021_extreme_anomaly_vs_own_history", "2021 is an extreme outlier vs. this metro's own history",
  "Not just \"worth a look\" -- this is the small handful of metros where 2021 is dramatically outside anything else in their own history, like San Francisco's 2021 Local Plug swing (roughly 9 standard deviations from its own normal range).",
  "Output", "Critical", "Any of domestic/international/Local Plug/total is more than 5.0 standard deviations from this metro's own 2013-2019 & 2022-2024 average",
  "This is the SAME check as flag_2021_anomaly_vs_own_history above, reported at a stricter cutoff -- not a separate computation. A metro clearing this bar also clears the 3.0 bar, so both flags are TRUE for that row by design; this one exists to separate the handful of truly extreme cases from the wider, lower-urgency list the 3.0 cutoff alone produces. Checked against the real data: only about 6 of 131 metros clear 5.0 for 2021, vs. roughly 38 that clear 3.0 -- a real, meaningful gap between \"definitely look at this\" and \"maybe, if you have time.\"",
  
  "flag_2011_2012_extreme_anomaly_vs_own_history", "2011/2012 is an extreme outlier vs. this metro's own history",
  "Same idea as the 2021 extreme version above, applied to 2011 and 2012.",
  "Output", "Critical", "Any of domestic/international/Local Plug/total is more than 5.0 standard deviations from this metro's own 2013-2019 & 2022-2024 average",
  "Same reasoning as flag_2021_extreme_anomaly_vs_own_history -- the same check as flag_2011_2012_anomaly_vs_own_history, reported at the stricter 5.0 cutoff.",
  
  "flag_early_offset_swing", "Early-year break: the year before this one is out of line",
  "In 2012-2014, the PEP inputs and the Local Plug moved against each other while total growth barely changed -- meaning the PRIOR year doesn't line up with the years that follow (e.g. Phoenix and Las Vegas 2011).",
  "Output", "Note", "Offset swing size >= 4x this metro's typical, with >80% cancellation, in a 2012-2014 year-over-year transition",
  "Drives suggested_start_year: the series should start no earlier than the last year flagged here (or 2011 if none). Informational -- the early years may be real, but they don't line up with the rest of the series, so they aren't worth publishing. See section 11b for the full logic and why the Local Plug acts as a canary for the PEP inputs.",
  
  "flag_offset_swing_in_window", "PEP inputs and the Local Plug swung against each other",
  "Inside the years we'd publish, the PEP inputs and the Local Plug moved in opposite directions by nearly the same amount while total growth stayed roughly flat -- the signature of the residual absorbing a change in an input.",
  "Output", "Warning", "Offset swing size >= 8x this metro's typical, with >80% cancellation, in any year after suggested_start_year; swings that continue in the same direction the next year are excluded",
  "Compares the change in domestic (and separately domestic + international) against the change in the Local Plug, scaled by that metro's own typical year-to-year move. Real multi-year transitions (e.g. Chicago 2022-2023) are filtered out by the persistence check. A screening flag only: it says where to look, not which side is wrong, and not every hit is a data problem. Together with negative growth and extreme 2021 outliers it forms the short Publish Review list.",
  
  "flag_negative_household_growth", "Total households shrank this year",
  "This metro's total household count actually went down this year, not just grew slowly.",
  "Output", "Warning", "total_hh_growth < 0",
  "Not impossible -- some metros genuinely do lose households in a given year -- but uncommon enough, and different enough from normal growth, that it's always worth a look. Worth checking whether it's a real, small, or newly-split geography (e.g. a small MDivision) where a modest swing reads as a large percentage change, versus an actual reversal in a bigger market.",
  
  "flag_domestic_skew", "National domestic total looks lopsided (rollup only)",
  "Across all 99 metros, domestic moves are leaning heavily one direction instead of roughly balancing out.",
  "Rollup", "Note", "|sum of domestic HH moves across all metros| / sum of |domestic HH moves| > 60%",
  "Domestic migration among our 99 metros is a reallocation, not new growth, so the pooled total shouldn't be too one-sided. Some tilt is expected (our 99 metros don't cover the whole country), so this is a soft/informational check, not a hard failure.",
  
  "flag_international_yoy_jump", "National international total jumped (rollup only)",
  "International moves, summed across all metros, jumped more than 50% from the year before.",
  "Rollup", "Note", "|pooled international HH moves YoY change| > 50%",
  "International migration is genuinely volatile (policy-driven), so this is informational rather than a hard fail -- flags a year worth a sentence of explanation in the writeup, not necessarily an error."
)

## ---------------------------------------------------------------------
## 14. METRO REVIEW SUMMARY (one row per metro: does it need a look, and why)  [QA/QC]
## ---------------------------------------------------------------------
## This is the actual "spin-through" tab -- everything else in this
## workbook is either raw data (Decomposition) or documentation (Flag
## Definitions). This tab answers one question per metro: does it need a
## human look, and in plain language, why. Only Warning/Critical flags
## count toward "needs review" -- Note-tier items (known messy years,
## shared geography, one-component-dominant) are real but not
## action-required, so they're called out separately rather than
## inflating the main review list.

## Single source of truth: for every flag that can appear in the review
## summary, decide right here whether a given TRUE value actually means
## "needs a look" once we account for things the pipeline already
## handles. Both the plain-language text below and the severity used to
## sort/filter come from these same columns, so they can't disagree with
## each other the way an earlier version of this section did (thin-sample
## headship was showing up in the text on rows where the state-level
## fallback had already fixed it, because the text used the raw flag
## while severity used the fallback-aware version).
decomposition_qa_full <- decomposition_qa_full %>%
  mutate(
    # Thin sample only needs a look if the fallback couldn't rescue it.
    # Under the current whole-series base-case logic (section 7b), a
    # metro that's EVER thin in 2012-2024 moves its ENTIRE series to the
    # state branch, so headship_state_fallback_used is TRUE for all of
    # that metro's rows -- meaning these two should now rarely or never
    # fire in practice (the fallback structurally covers every thin
    # metro by construction, not just some years). Left in as a
    # defensive check rather than removed outright, in case that
    # assumption ever breaks.
    review_thin_headship = flag_thin_headship & !headship_state_fallback_used,
    review_thin_hhsize = flag_thin_hhsize & !hhsize_state_fallback_used,
    # Neither the "no data ever" flags nor the per-year zero-sample
    # flags are added to the review-worthy set here. Both are constant
    # (or near-constant) across a metro's whole 15-row series, so
    # folding them into the per-year years_and_issues text would repeat
    # the same line 15 times (as it did for Boulder, Kennewick,
    # Killeen, Lexington, Savannah, Winchester before this fix). Both
    # get their own ONE-ROW-PER-METRO summary columns in Metro Review
    # Summary instead (no_metro_level_data_ever_note and the
    # zero_*_years_summary columns below) -- same treatment as Greeley.
    # They're still fully visible per-year on the Decomposition tab for
    # anyone who wants that detail.
    review_headship_volatility = flag_headship_volatility,
    review_headship_implausible = flag_headship_implausible,
    # No exclusion for shared-geography metros here (section 3's county
    # resolution fix means domestic/international components are now
    # correctly scaled to each MDivision's own counties, not the parent
    # MSA's full total) -- a magnitude-band trip for one of these metros
    # is a genuine signal again, same as any other metro.
    review_magnitude_band = flag_magnitude_band,
    review_identity_check = flag_identity_check,
    review_sign_flip_domestic = flag_sign_flip_domestic,
    review_sign_flip_within = flag_sign_flip_within,
    review_households_level_discontinuity = flag_households_level_discontinuity,
    review_2021_anomaly = flag_2021_anomaly_vs_own_history,
    review_2011_2012_anomaly = flag_2011_2012_anomaly_vs_own_history,
    # Separate review-text entries for the extreme tier (not just a
    # severity relabel) -- when a metro clears the extreme bar, BOTH
    # this and the ordinary review_2021_anomaly above are TRUE for that
    # row, and row_max_severity (below) takes the higher of the two, so
    # an extreme case correctly reads as Critical here, not capped at
    # the ordinary tier's Warning the way a single static severity
    # lookup would leave it.
    review_2021_extreme_anomaly = flag_2021_extreme_anomaly_vs_own_history,
    review_2011_2012_extreme_anomaly = flag_2011_2012_extreme_anomaly_vs_own_history,
    review_negative_household_growth = flag_negative_household_growth,
    review_offset_swing_in_window = flag_offset_swing_in_window
  )

plain_labels <- c(
  review_thin_headship = "thin sample - headship (fallback didn't cover it)",
  review_thin_hhsize = "thin sample - household size (fallback didn't cover it)",
  review_headship_volatility = "headship jumped a lot",
  review_headship_implausible = "headship looks off",
  review_magnitude_band = "one piece looks too big",
  review_identity_check = "math doesn't add up",
  review_sign_flip_domestic = "flip-flopping (domestic)",
  review_sign_flip_within = "flip-flopping (Local Plug)",
  review_households_level_discontinuity = "household count jumped oddly",
  review_2021_anomaly = "2021 looks off vs. this metro's own history",
  review_2011_2012_anomaly = "2011/2012 looks off vs. this metro's own history",
  review_2021_extreme_anomaly = "2021 is an EXTREME outlier vs. this metro's own history",
  review_2011_2012_extreme_anomaly = "2011/2012 is an EXTREME outlier vs. this metro's own history",
  review_negative_household_growth = "total households shrank this year",
  review_offset_swing_in_window = "PEP inputs and the Local Plug swung against each other"
)
severity_by_flag <- c(
  review_thin_headship = "Warning",
  review_thin_hhsize = "Warning",
  review_headship_volatility = "Warning",
  review_headship_implausible = "Warning",
  review_magnitude_band = "Warning",
  review_identity_check = "Critical",
  review_sign_flip_domestic = "Warning",
  review_sign_flip_within = "Warning",
  review_households_level_discontinuity = "Critical",
  review_2021_anomaly = "Warning",
  review_2011_2012_anomaly = "Warning",
  review_2021_extreme_anomaly = "Critical",
  review_2011_2012_extreme_anomaly = "Critical",
  review_negative_household_growth = "Warning",
  review_offset_swing_in_window = "Warning"
)
review_worthy_flag_cols <- names(plain_labels)

# Per metro-year: which review-worthy flags actually fired, as a single
# string, plus the highest severity among them -- both built from the
# exact same TRUE/FALSE values, so they can't drift apart.
row_review_text <- decomposition_qa_full %>%
  rowwise() %>%
  mutate(
    triggered = {
      vals <- c_across(all_of(review_worthy_flag_cols))
      vals[is.na(vals)] <- FALSE   # first-year rows have NA for lag-based flags; treat as "not triggered"
      hits <- review_worthy_flag_cols[vals]
      if (length(hits) == 0) NA_character_
      else paste(plain_labels[hits], collapse = ", ")
    },
    row_max_severity = {
      vals <- c_across(all_of(review_worthy_flag_cols))
      vals[is.na(vals)] <- FALSE
      hits <- review_worthy_flag_cols[vals]
      if (length(hits) == 0) NA_character_
      else names(sort(severity_rank[severity_by_flag[hits]], decreasing = TRUE))[1]
    }
  ) %>%
  ungroup() %>%
  filter(!is.na(triggered)) %>%
  arrange(metro, year) %>%
  mutate(year_text = paste0(year, ": ", triggered))

# Shared-geography partners, by name, for the context column.
## NOTE: earlier versions of this block used group_by(metro = metro_a),
## which renames/shadows the `metro` column from the join -- so the
## summarize() below ended up aggregating the grouping key (the metro
## itself) instead of its actual partner, and every metro showed up
## "sharing" with itself. Fixed by keeping the two sides distinctly
## named (metro_a / metro_b) all the way through.
shared_geography_partners <- metro_signatures %>%
  filter(msa_signature %in% shared_geography_signatures) %>%
  group_by(msa_signature) %>%
  summarize(partners = list(metro), .groups = "drop") %>%
  unnest(partners) %>%
  rename(metro_a = partners) %>%
  left_join(metro_signatures %>% select(msa_signature, metro_b = metro), by = "msa_signature", relationship = "many-to-many") %>%
  filter(metro_b != metro_a) %>%
  group_by(metro = metro_a) %>%
  summarize(shares_geography_with = paste(sort(unique(metro_b)), collapse = "; "), .groups = "drop")

# Note-tier context per metro (known messy years present, in case that's
# useful context even though it doesn't drive "needs review").
note_context <- decomposition_qa_full %>%
  filter(flag_known_anomaly_year) %>%
  distinct(metro, year) %>%
  group_by(metro) %>%
  summarize(known_messy_years = paste(sort(year), collapse = ", "), .groups = "drop")

# Concise summary of the per-year zero-sample flags: count plus the
# ACTUAL affected years, not a min-max range -- a min-max range reads as
# a solid gap across the whole span even when the real gaps are
# scattered (e.g. Hilton Head is missing 2013 and 2022-2024, not
# everything from 2013 to 2024). Contiguous runs are compressed into a
# "start-end" range for readability; isolated years are listed on their
# own -- so a metro with no data at all across the whole core period
# reads as one clean range (e.g. "2012-2024"), not thirteen comma-
# separated years, while a scattered gap like Hilton Head's still shows
# accurately as two separate pieces.
compress_year_ranges <- function(yrs) {
  yrs <- sort(unique(yrs))
  breaks <- c(0, which(diff(yrs) > 1), length(yrs))
  vapply(seq_len(length(breaks) - 1), function(i) {
    chunk <- yrs[(breaks[i] + 1):breaks[i + 1]]
    if (length(chunk) == 1) as.character(chunk) else paste0(chunk[1], "-", chunk[length(chunk)])
  }, character(1))
}
summarize_zero_years <- function(yrs) {
  if (length(yrs) == 0) return(NA_character_)
  yrs <- sort(yrs)
  paste0(length(yrs), " years: ", paste(compress_year_ranges(yrs), collapse = ", "))
}
zero_sample_context <- decomposition_qa_full %>%
  group_by(metro) %>%
  summarize(
    zero_headship_years_summary = summarize_zero_years(year[flag_zero_headship_sample_this_year]),
    zero_hhsize_years_summary = summarize_zero_years(year[flag_zero_hhsize_sample_this_year]),
    .groups = "drop"
  )

## Publish-review roll-up (one row per metro): the short list of metros
## to look at before publishing, plus the suggested start year. A metro
## lands on the list if, within its suggested window (suggested_start_year
## through the latest year), ANY of these is true:
##   - an inputs-vs-Local-Plug swing at or above SWING_REVIEW_MIN_SIZE
##   - total household growth is negative in a year
##   - 2021 is an extreme outlier vs. the metro's own history (11a)
## The years BEFORE the suggested start year are deliberately ignored --
## they are already being left out of the published series.
publish_review_by_metro <- decomposition_qa_full %>%
  arrange(metro, year) %>%   # decomposition_qa_full is sorted by flag_count upstream; years in the text need to be chronological
  group_by(metro, metrocode) %>%
  summarize(
    suggested_start_year = first(suggested_start_year),
    swing_years = {
      i <- which(flag_offset_swing_in_window %in% TRUE)
      if (length(i) == 0) "" else paste0(year[i], " (", sprintf("%.1f", offset_swing_size[i]), "x)", collapse = ", ")
    },
    # The numbers BEHIND each cutoff, reported for every metro whether or
    # not it clears the bar, so metros sitting just under (or just over)
    # a cutoff can be eyeballed to check the cutoff was a sensible choice.
    largest_swing_size_in_window = {
      i <- which(year > suggested_start_year & !is.na(offset_swing_size))
      if (length(i) == 0) 0 else max(offset_swing_size[i])
    },
    largest_swing_year = {
      i <- which(year > suggested_start_year & !is.na(offset_swing_size))
      if (length(i) == 0 || max(offset_swing_size[i]) == 0) NA_integer_ else as.integer(year[i][which.max(offset_swing_size[i])])
    },
    largest_early_swing_size = {
      i <- which(year %in% SWING_EARLY_YEARS & !is.na(offset_swing_size))
      if (length(i) == 0) 0 else max(offset_swing_size[i])
    },
    largest_early_swing_year = {
      i <- which(year %in% SWING_EARLY_YEARS & !is.na(offset_swing_size))
      if (length(i) == 0 || max(offset_swing_size[i]) == 0) NA_integer_ else as.integer(year[i][which.max(offset_swing_size[i])])
    },
    lowest_total_growth_in_window = {
      i <- which(year >= suggested_start_year & !is.na(total_hh_growth))
      if (length(i) == 0) NA_real_ else min(total_hh_growth[i])
    },
    lowest_total_growth_year = {
      i <- which(year >= suggested_start_year & !is.na(total_hh_growth))
      if (length(i) == 0) NA_integer_ else as.integer(year[i][which.min(total_hh_growth[i])])
    },
    zscore_2021_vs_own_history = {
      z <- max_abs_zscore_vs_own_history[year == 2021]
      if (length(z) == 0) NA_real_ else z[1]
    },
    negative_growth_years = {
      i <- which((flag_negative_household_growth %in% TRUE) & year >= suggested_start_year)
      if (length(i) == 0) "" else paste(year[i], collapse = ", ")
    },
    extreme_2021_outlier = any((flag_2021_extreme_anomaly_vs_own_history %in% TRUE) & year >= suggested_start_year),
    .groups = "drop"
  ) %>%
  mutate(
    publish_review = swing_years != "" | negative_growth_years != "" | extreme_2021_outlier,
    publish_review_reasons = vapply(seq_len(n()), function(k) {
      parts <- c(
        if (swing_years[k] != "") paste0("inputs vs. Local Plug swing: ", swing_years[k]),
        if (negative_growth_years[k] != "") paste0("negative household growth: ", negative_growth_years[k]),
        if (extreme_2021_outlier[k]) "extreme 2021 outlier vs. own history"
      )
      paste(parts, collapse = "; ")
    }, character(1))
  )

## ALL metros, not just the ones on the review list, sorted by the
## largest in-window swing so the cutoff (SWING_REVIEW_MIN_SIZE) falls
## partway down the page and the metros on either side of it sit next to
## each other. Filter needs_publish_review to see just the list.
publish_review_list <- publish_review_by_metro %>%
  arrange(desc(largest_swing_size_in_window), desc(zscore_2021_vs_own_history), metro) %>%
  transmute(
    metro, metro_code = metrocode,
    needs_publish_review = if_else(publish_review, "Yes", "No"),
    suggested_start_year,
    why_review = publish_review_reasons,
    largest_inputs_vs_local_plug_swing_in_window = largest_swing_size_in_window,
    largest_swing_year,
    largest_early_swing_2012_2014 = largest_early_swing_size,
    largest_early_swing_year,
    lowest_total_household_growth_in_window = lowest_total_growth_in_window,
    lowest_total_household_growth_year = lowest_total_growth_year,
    zscore_2021_vs_own_history
  )

## ---------------------------------------------------------------------
## 14a. COMMON-START-YEAR SCENARIOS  [QA/QC]
## ---------------------------------------------------------------------
## If every metro has to start in the same year S, is S itself a
## discontinuity? A metro "fails" start year S at a given bar if the swing
## INTO year S+1 is at or above that size. It is the same test
## suggested_start_year uses -- a swing into year t means year t-1 doesn't
## line up with the years that follow -- applied to a single candidate S.
##
## Only that first transition matters for the choice of start year. Breaks
## later in the series, including the post-2021 shift, are a separate
## question handled on the Publish Review tab and do not count here. (A
## one-year spike at S+1 would also trip this, since it breaks the link
## between S and S+1 either way.) Candidate start years stop at 2019: a
## start in 2020 or later would sit on the COVID-era years themselves.
##
## Bars: 4x is the bar suggested_start_year uses; 8x is the stricter
## Publish Review bar, shown as a sensitivity check.

SCENARIO_START_YEARS <- 2011:2019

start_year_scenarios <- bind_rows(lapply(SCENARIO_START_YEARS, function(S) {
  into_next_year <- decomposition_qa_full %>% filter(year == S + 1)
  tibble(
    common_start_year = S,
    violators_4x_swing = sum(into_next_year$offset_swing_size >= SWING_EARLY_MIN_SIZE, na.rm = TRUE),
    violators_8x_swing = sum(into_next_year$offset_swing_size >= SWING_REVIEW_MIN_SIZE, na.rm = TRUE)
  )
}))

## Which metros fail which start years, with the swing size that tripped it.
start_year_by_metro <- decomposition_qa_full %>%
  filter((year - 1) %in% SCENARIO_START_YEARS) %>%
  arrange(metro, year) %>%
  group_by(metro, metrocode) %>%
  summarize(
    number_of_start_years_failed_4x = sum(offset_swing_size >= SWING_EARLY_MIN_SIZE, na.rm = TRUE),
    start_years_failed_4x = {
      i <- which(offset_swing_size >= SWING_EARLY_MIN_SIZE)
      if (length(i) == 0) "" else paste0(year[i] - 1, " (", sprintf("%.1f", offset_swing_size[i]), "x)", collapse = ", ")
    },
    start_years_failed_8x = {
      i <- which(offset_swing_size >= SWING_REVIEW_MIN_SIZE)
      if (length(i) == 0) "" else paste0(year[i] - 1, " (", sprintf("%.1f", offset_swing_size[i]), "x)", collapse = ", ")
    },
    .groups = "drop"
  ) %>%
  arrange(desc(number_of_start_years_failed_4x), metro) %>%
  select(metro, metro_code = metrocode, number_of_start_years_failed_4x,
         start_years_failed_4x, start_years_failed_8x)

metro_review_summary <- decomposition_qa_full %>%
  distinct(metro, metrocode) %>%
  left_join(publish_review_by_metro %>% select(metro, suggested_start_year, publish_review), by = "metro") %>%
  left_join(
    row_review_text %>%
      group_by(metro) %>%
      summarize(
        num_years_flagged = n(),
        highest_severity = names(sort(severity_rank[row_max_severity], decreasing = TRUE))[1],
        years_and_issues = paste(year_text, collapse = " | "),
        .groups = "drop"
      ),
    by = "metro"
  ) %>%
  left_join(shared_geography_partners, by = "metro") %>%
  left_join(note_context, by = "metro") %>%
  left_join(zero_sample_context, by = "metro") %>%
  left_join(metro_no_headship_data_ever, by = "metrocode") %>%
  left_join(metro_no_hhsize_data_ever, by = "metrocode") %>%
  mutate(
    # The "no metro-level data, ever" condition is Critical severity and
    # must count toward needs_review/highest_severity on its own --
    # explicitly, not by coincidence of some other flag also firing for
    # the same metro. It's deliberately NOT part of the per-year
    # row_review_text mechanism above (that's what caused the old
    # 15-times-repeated text), so it has to be folded in here instead.
    no_data_ever_critical = no_metro_level_headship_data_ever | no_metro_level_hhsize_data_ever,
    needs_review = if_else(!is.na(num_years_flagged) | no_data_ever_critical, "Yes", "No"),
    highest_severity = case_when(
      no_data_ever_critical ~ "Critical",
      is.na(highest_severity) ~ "None",
      TRUE ~ highest_severity
    ),
    num_years_flagged = if_else(is.na(num_years_flagged), 0L, as.integer(num_years_flagged)),
    years_and_issues = if_else(is.na(years_and_issues), "", years_and_issues),
    shares_geography_with = if_else(is.na(shares_geography_with), "", shares_geography_with),
    known_messy_years = if_else(is.na(known_messy_years), "", known_messy_years),
    zero_headship_years_summary = if_else(is.na(zero_headship_years_summary), "", zero_headship_years_summary),
    zero_hhsize_years_summary = if_else(is.na(zero_hhsize_years_summary), "", zero_hhsize_years_summary)
  ) %>%
  select(metro, metro_code = metrocode, needs_review, highest_severity,
         years_needing_review_count = num_years_flagged,
         years_and_issues_detail = years_and_issues,
         shares_new_immigrant_headship_data_with = shares_geography_with,
         known_data_quality_years = known_messy_years,
         zero_metro_level_headship_sample_years = zero_headship_years_summary,
         zero_metro_level_household_size_sample_years = zero_hhsize_years_summary,
         suggested_start_year,
         needs_publish_review = publish_review) %>%
  mutate(needs_publish_review = if_else(needs_publish_review, "Yes", "No")) %>%
  arrange(desc(needs_review), factor(highest_severity, levels = c("Critical", "Warning", "None")),
          desc(years_needing_review_count), metro)

## ---------------------------------------------------------------------
## 15. OUTPUT  [OUTPUT]
## ---------------------------------------------------------------------
## Column names below are display-only renames applied right before
## writing each tab -- built as separate "_display" copies so none of
## the tested computation logic above has to change.

print(decomposition_qa, n = Inf)

decomposition_display <- decomposition_qa %>%
  select(
    metro, metro_code = metrocode, year,
    net_domestic_migration_persons = pep_dnm,
    net_international_migration_persons = pep_inm,
    average_mover_household_size = weighted_hhsize,
    household_size_state_fallback_used = hhsize_state_fallback_used,
    new_immigrant_headship_rate = headship_rate,
    new_immigrant_headship_state_fallback_used = headship_state_fallback_used,
    non_filer_household_share = non_filer_pct_w,
    non_filer_mobility_ratio = mobility_ratio_w,
    domestic_household_moves_before_bias_correction = domestic_hh_moves_raw,
    domestic_household_moves_net = domestic_hh_moves_bias_corrected,
    international_household_moves_net = international_hh_moves,
    total_household_growth = total_hh_growth,
    local_plug = within_metro_hh_growth,
    total_households = households_level,
    thin_sample_new_immigrant_headship_flag = flag_thin_headship,
    thin_sample_household_size_flag = flag_thin_hhsize,
    no_metro_level_headship_data_ever_flag = flag_no_headship_data_ever,
    no_metro_level_household_size_data_ever_flag = flag_no_hhsize_data_ever,
    zero_metro_level_headship_sample_this_year_flag = flag_zero_headship_sample_this_year,
    zero_metro_level_household_size_sample_this_year_flag = flag_zero_hhsize_sample_this_year,
    new_immigrant_headship_volatility_flag = flag_headship_volatility,
    new_immigrant_headship_implausible_flag = flag_headship_implausible,
    known_data_quality_year_flag = flag_known_anomaly_year,
    component_magnitude_flag = flag_magnitude_band,
    component_sum_mismatch_flag = flag_identity_check,
    domestic_moves_sign_flip_flag = flag_sign_flip_domestic,
    local_plug_sign_flip_flag = flag_sign_flip_within,
    single_component_dominance_flag = flag_component_dominance,
    total_households_discontinuity_flag = flag_households_level_discontinuity,
    shared_new_immigrant_headship_data_flag = flag_shared_geography,
    year_2021_anomaly_vs_own_history_flag = flag_2021_anomaly_vs_own_history,
    year_2011_2012_anomaly_vs_own_history_flag = flag_2011_2012_anomaly_vs_own_history,
    year_2021_extreme_anomaly_vs_own_history_flag = flag_2021_extreme_anomaly_vs_own_history,
    year_2011_2012_extreme_anomaly_vs_own_history_flag = flag_2011_2012_extreme_anomaly_vs_own_history,
    negative_household_growth_flag = flag_negative_household_growth,
    early_year_inputs_vs_local_plug_swing_flag = flag_early_offset_swing,
    inputs_vs_local_plug_swing_in_window_flag = flag_offset_swing_in_window,
    inputs_vs_local_plug_swing_size = offset_swing_size,
    suggested_start_year = suggested_start_year,
    domestic_zscore_vs_own_history = domestic_hh_moves_bias_corrected_zscore,
    international_zscore_vs_own_history = international_hh_moves_zscore,
    local_plug_zscore_vs_own_history = within_metro_hh_growth_zscore,
    total_growth_zscore_vs_own_history = total_hh_growth_zscore,
    max_zscore_vs_own_history = max_abs_zscore_vs_own_history,
    total_flags_triggered = flag_count,
    highest_flag_severity = max_severity
  )

yearly_rollup_display <- yearly_rollup %>%
  select(
    year,
    metro_count = n_metros,
    total_net_domestic_migration_persons = total_pep_dnm,
    total_net_international_migration_persons = total_pep_inm,
    total_domestic_household_moves_net = total_domestic_hh_moves,
    total_international_household_moves_net = total_international_hh_moves,
    total_local_plug = total_within_metro_hh_growth,
    total_household_growth = total_hh_growth,
    total_households = total_households_level,
    domestic_share_of_growth = pct_domestic,
    international_share_of_growth = pct_international,
    local_plug_share_of_growth = pct_within_metro,
    national_domestic_skew_flag = flag_domestic_skew,
    national_international_yoy_jump_flag = flag_international_yoy_jump
  )

state_weighting_display <- weighted_metro_nonfiler %>%
  left_join(metro_list %>% select(metro, metrocode), by = "metrocode") %>%
  select(
    metro, metro_code = metrocode,
    non_filer_household_share = non_filer_pct_w,
    non_filer_mobility_ratio = mobility_ratio_w
  )

flag_definitions_display <- flag_definitions %>%
  mutate(flag_column = case_when(
    flag_column == "flag_thin_headship" ~ "thin_sample_new_immigrant_headship_flag",
    flag_column == "flag_thin_hhsize" ~ "thin_sample_household_size_flag",
    flag_column == "flag_no_headship_data_ever" ~ "no_metro_level_headship_data_ever_flag",
    flag_column == "flag_no_hhsize_data_ever" ~ "no_metro_level_household_size_data_ever_flag",
    flag_column == "flag_zero_headship_sample_this_year" ~ "zero_metro_level_headship_sample_this_year_flag",
    flag_column == "flag_zero_hhsize_sample_this_year" ~ "zero_metro_level_household_size_sample_this_year_flag",
    flag_column == "flag_headship_volatility" ~ "new_immigrant_headship_volatility_flag",
    flag_column == "flag_headship_implausible" ~ "new_immigrant_headship_implausible_flag",
    flag_column == "flag_known_anomaly_year" ~ "known_data_quality_year_flag",
    flag_column == "flag_shared_geography" ~ "shared_new_immigrant_headship_data_flag",
    flag_column == "flag_magnitude_band" ~ "component_magnitude_flag",
    flag_column == "flag_identity_check" ~ "component_sum_mismatch_flag",
    flag_column == "flag_sign_flip_domestic" ~ "domestic_moves_sign_flip_flag",
    flag_column == "flag_sign_flip_within" ~ "local_plug_sign_flip_flag",
    flag_column == "flag_component_dominance" ~ "single_component_dominance_flag",
    flag_column == "flag_households_level_discontinuity" ~ "total_households_discontinuity_flag",
    flag_column == "flag_2021_anomaly_vs_own_history" ~ "year_2021_anomaly_vs_own_history_flag",
    flag_column == "flag_2011_2012_anomaly_vs_own_history" ~ "year_2011_2012_anomaly_vs_own_history_flag",
    flag_column == "flag_2021_extreme_anomaly_vs_own_history" ~ "year_2021_extreme_anomaly_vs_own_history_flag",
    flag_column == "flag_2011_2012_extreme_anomaly_vs_own_history" ~ "year_2011_2012_extreme_anomaly_vs_own_history_flag",
    flag_column == "flag_early_offset_swing" ~ "early_year_inputs_vs_local_plug_swing_flag",
    flag_column == "flag_offset_swing_in_window" ~ "inputs_vs_local_plug_swing_in_window_flag",
    flag_column == "flag_negative_household_growth" ~ "negative_household_growth_flag",
    flag_column == "flag_domestic_skew" ~ "national_domestic_skew_flag",
    flag_column == "flag_international_yoy_jump" ~ "national_international_yoy_jump_flag",
    TRUE ~ flag_column
  )) %>%
  rename(flag_column_name = flag_column)

## --- FINAL OUTPUT: total household growth and its three components ---
## Built straight from `decomposition` (section 9), so it carries no
## flags, z-scores, or intermediate inputs. Same numbers as the matching
## columns on the Decomposition tab, just sorted by metro and year.
final_output <- decomposition %>%
  arrange(metro, year) %>%
  transmute(
    metro, metro_code = metrocode, year,
    total_household_growth = total_hh_growth,
    domestic_household_moves_net = domestic_hh_moves_bias_corrected,
    international_household_moves_net = international_hh_moves,
    local_plug = within_metro_hh_growth
  )

final_output_all_metros <- final_output %>%
  group_by(year) %>%
  summarize(
    metro_count = n_distinct(metro),
    total_household_growth = sum(total_household_growth, na.rm = TRUE),
    domestic_household_moves_net = sum(domestic_household_moves_net, na.rm = TRUE),
    international_household_moves_net = sum(international_household_moves_net, na.rm = TRUE),
    local_plug = sum(local_plug, na.rm = TRUE),
    .groups = "drop"
  )

# The three components must add back to the total (the Local Plug is the
# residual, so this holds by construction). Checked here so the clean
# file can't go out if a join or NA problem ever breaks that.
final_sum_gap <- with(final_output, abs(total_household_growth -
  (domestic_household_moves_net + international_household_moves_net + local_plug)))
if (any(final_sum_gap > 1, na.rm = TRUE)) {
  warning(sum(final_sum_gap > 1, na.rm = TRUE),
          " metro-year(s) in the final output where the three components don't add up to total household growth.")
}
final_missing <- sum(!complete.cases(final_output))
if (final_missing > 0) {
  warning(final_missing, " metro-year(s) in the final output have a blank value (e.g. missing total household growth or PEP data).")
}

add_final_output_tabs <- function(wb) {
  num_style <- createStyle(numFmt = "#,##0")
  hdr_style <- createStyle(textDecoration = "bold")
  addWorksheet(wb, "Final Output")
  writeData(wb, "Final Output", final_output, headerStyle = hdr_style)
  addStyle(wb, "Final Output", num_style, rows = 2:(nrow(final_output) + 1), cols = 4:7, gridExpand = TRUE)
  freezePane(wb, "Final Output", firstRow = TRUE)
  setColWidths(wb, "Final Output", cols = 1:7, widths = "auto")
  addWorksheet(wb, "Final Output - All Metros")
  writeData(wb, "Final Output - All Metros", final_output_all_metros, headerStyle = hdr_style)
  addStyle(wb, "Final Output - All Metros", num_style, rows = 2:(nrow(final_output_all_metros) + 1), cols = 3:6, gridExpand = TRUE)
  freezePane(wb, "Final Output - All Metros", firstRow = TRUE)
  setColWidths(wb, "Final Output - All Metros", cols = 1:6, widths = "auto")
  invisible(wb)
}

# Standalone clean workbook -- the file to share.
wb_final <- createWorkbook()
add_final_output_tabs(wb_final)
saveWorkbook(wb_final, FINAL_XLSX, overwrite = TRUE)

## --- MAIN WORKBOOK: final output first, then QA/QC and comparison tabs ---
wb <- createWorkbook()
add_final_output_tabs(wb)
addWorksheet(wb, "Metro Review Summary")
writeData(wb, "Metro Review Summary", metro_review_summary)
addWorksheet(wb, "Publish Review")
writeData(wb, "Publish Review", publish_review_list)
addWorksheet(wb, "Start Year Scenarios")
writeData(wb, "Start Year Scenarios", start_year_scenarios)
addWorksheet(wb, "Start Year By Metro")
writeData(wb, "Start Year By Metro", start_year_by_metro)
addWorksheet(wb, "Decomposition")
writeData(wb, "Decomposition", decomposition_display)
addWorksheet(wb, "Yearly Rollup")
writeData(wb, "Yearly Rollup", yearly_rollup_display)
addWorksheet(wb, "Flag Definitions")
writeData(wb, "Flag Definitions", flag_definitions_display)
addWorksheet(wb, "State Weighting")
writeData(wb, "State Weighting", state_weighting_display)
addWorksheet(wb, "Headship Rate Options")
writeData(wb, "Headship Rate Options", headship_options)
addWorksheet(wb, "Household Size Options")
writeData(wb, "Household Size Options", household_size_options)
saveWorkbook(wb, OUTPUT_XLSX, overwrite = TRUE)

cat("Done. Final output:", FINAL_XLSX, "\n")
cat("Full workbook (final output + QA/QC tabs):", OUTPUT_XLSX, "\n")
cat("Flag summary:\n")
print(decomposition_qa %>% count(max_severity))