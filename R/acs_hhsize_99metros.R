## =====================================================================
## acs_hhsize_99metros.R
##
## Purpose:
##   Weighted average household size for mover households (in/out), for
##   the 50-metro household growth decomposition project, 2011-2024.
##
##   Metro resolution uses county_to_msa_key.xlsx (JBREC_Special/
##   MDivision/MSA columns) -- the same proven approach from the
##   earlier Melissa vs. PEP project. Note: the raw PEP files' own
##   JBREC_Custom column is NOT used here -- it only covers 2 of the 16
##   asterisked metros in this project's list (Chicago and Raleigh-
##   Durham), so relying on it alone silently failed to resolve the
##   other 14 (New York, Miami, LA, SF, Seattle, Detroit, Dallas, etc.).
## =====================================================================

library(dplyr)
library(ipumsr)
library(purrr)
library(tidyr)
library(readxl)

## ---------------------------------------------------------------------
## 1. CONFIG
## ---------------------------------------------------------------------

## Paths are relative to the project root -- open the .Rproj first.
if (!dir.exists("inputs")) stop("Can't find the inputs folder. Open metro-household-growth-decomposition.Rproj (or setwd() to the repo root) and rerun.")
INPUT_DIR  <- "inputs"
OUTPUT_DIR <- "outputs"

CROSSWALK_PATH <- file.path(INPUT_DIR, "county_to_msa_key.xlsx")
TOP_METRO_PATH <- file.path(INPUT_DIR, "top_metro_list.xlsx")

YEARS <- c(2011:2019, 2021:2024)  # 2020 excluded (no standard ACS 1-year that year)

OUTPUT_XLSX <- file.path(OUTPUT_DIR, "metro_mover_avg_hhsize_99metros.xlsx")

USE_API <- TRUE
EXTRACT_DESCRIPTION <- "Metro mover household size, 99 metros, 2011-2024"

# Only used if USE_API is FALSE
DDI_PATH  <- "your_extract.xml"
DATA_PATH <- NULL

## ---------------------------------------------------------------------
## 2. RESOLVE EACH METRO TO ITS FULL UNDERLYING MSA(S)
## ---------------------------------------------------------------------
## A metro's Metrocode can be: a JBREC_Special combo code (combines
## multiple real MSAs, e.g. Raleigh-Durham), an MDivision code (a
## single metro division within one real MSA, e.g. every single-
## asterisk metro in your list), or already a real MSA code directly.
## This resolves all three cases the same proven way as the earlier
## Melissa vs. PEP project.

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

## ---------------------------------------------------------------------
## 3. GET DATA -- via API, or from an extract you already downloaded
## ---------------------------------------------------------------------
## Requires an IPUMS API key. One-time setup:
##   ipumsr::set_ipums_api_key("your-key-here", save = TRUE)

if (USE_API) {

  sample_codes <- paste0("us", YEARS, "a")

  extract_def <- define_extract_micro(
    collection  = "usa",
    description = EXTRACT_DESCRIPTION,
    samples     = sample_codes,
    variables = list(
      "YEAR", "SAMPLE", "SERIAL", "PERNUM", "RELATE",
      "NUMPREC", "HHWT", "PERWT", "MET2023", "MIGMET23", "STATEFIP", "MIGPLAC1",
      var_spec("MIGRATE1", case_selections = c("2", "3", "4"))
    )
  )

  submitted <- submit_extract(extract_def)
  cat("Extract submitted (number", submitted$number, "). Waiting for it to finish...\n")
  downloadable <- wait_for_extract(submitted)

  download_dir <- "ipums_extracts"
  if (!dir.exists(download_dir)) dir.create(download_dir, recursive = TRUE)
  extract_files <- download_extract(downloadable, download_dir = download_dir)
  raw <- read_ipums_micro(extract_files)

} else {

  if (is.null(DATA_PATH)) {
    raw <- read_ipums_micro(DDI_PATH)
  } else {
    ddi <- read_ipums_ddi(DDI_PATH)
    raw <- read_ipums_micro(ddi, data_file = DATA_PATH)
  }

}

raw <- raw %>% rename_with(tolower)

## ---------------------------------------------------------------------
## 4. COVERAGE CHECK
## ---------------------------------------------------------------------

coverage_check <- metro_list %>%
  rowwise() %>%
  mutate(n_rows_in_extract = nrow(dplyr::filter(raw, met2023 %in% underlying_msas))) %>%
  ungroup()

no_coverage <- coverage_check %>% filter(n_rows_in_extract == 0)
if (nrow(no_coverage) > 0) {
  warning(nrow(no_coverage), " metro(s) have zero rows in the extract at all -- IPUMS may not identify that MSA separately, or the resolution above may be wrong. See `no_coverage`.")
  print(no_coverage %>% select(metro, metrocode))
}

## ---------------------------------------------------------------------
## 5. CORE FUNCTION -- avg hh size for movers, one metro x one year x direction
## ---------------------------------------------------------------------

compute_mover_hhsize <- function(df, cbsas, yr, direction = c("in", "out")) {
  direction <- match.arg(direction)

  d <- df %>%
    filter(year == yr) %>%
    filter(relate == 1) %>%
    filter(migrate1 %in% c(2, 3, 4)) %>%
    filter(!is.na(met2023), !is.na(migmet23))

  d <- if (direction == "in") {
    d %>% filter(met2023 %in% cbsas, !(migmet23 %in% cbsas))
  } else {
    d %>% filter(migmet23 %in% cbsas, !(met2023 %in% cbsas))
  }

  if (nrow(d) == 0) {
    return(tibble::tibble(year = yr, n_obs = 0, n_households_est = 0,
                           n_persons_est = 0, avg_hhsize = NA_real_))
  }

  tibble::tibble(
    year              = yr,
    n_obs             = nrow(d),
    n_households_est  = sum(d$hhwt),
    n_persons_est     = sum(d$numprec * d$hhwt),
    avg_hhsize        = weighted.mean(d$numprec, d$hhwt, na.rm = TRUE)
  )
}

run_direction <- function(direction) {
  metro_list %>%
    mutate(
      series = map2(
        underlying_msas, metrocode,
        function(cbsas, mcode) {
          mname <- metro_list$metro[metro_list$metrocode == mcode][1]
          map_dfr(YEARS, ~ compute_mover_hhsize(raw, cbsas, .x, direction = direction)) %>%
            mutate(metro_name = mname, metrocode = mcode)
        }
      )
    ) %>%
    pull(series) %>%
    bind_rows() %>%
    relocate(metro_name, metrocode) %>%
    mutate(low_n_flag = n_obs < 100 & n_obs > 0)
}

results_in  <- run_direction("in")
results_out <- run_direction("out")

print(results_in, n = Inf)
print(results_out, n = Inf)

## ---------------------------------------------------------------------
## 6b. STATE-LEVEL HOUSEHOLD SIZE -- fallback for metro-years where the
## metro-level mover sample is too small to trust. Uses STATEFIP/
## MIGPLAC1 (the state-level analogue of MET2023/MIGMET23) -- same
## mover definition (in/out, any origin/destination), just at state
## geography instead of metro. Computed for every state present in the
## extract, same reasoning as the headship fallback: cheap once the
## data's downloaded, and reusable on its own.
## ---------------------------------------------------------------------

compute_mover_hhsize_state <- function(df, state_fip, yr, direction = c("in", "out")) {
  direction <- match.arg(direction)

  d <- df %>%
    filter(year == yr) %>%
    filter(relate == 1) %>%
    filter(migrate1 %in% c(2, 3, 4)) %>%
    filter(!is.na(statefip), !is.na(migplac1))

  d <- if (direction == "in") {
    d %>% filter(statefip == state_fip, migplac1 != state_fip)
  } else {
    d %>% filter(migplac1 == state_fip, statefip != state_fip)
  }

  if (nrow(d) == 0) {
    return(tibble::tibble(year = yr, n_obs = 0, n_households_est = 0,
                           n_persons_est = 0, avg_hhsize = NA_real_))
  }

  tibble::tibble(
    year              = yr,
    n_obs             = nrow(d),
    n_households_est  = sum(d$hhwt),
    n_persons_est     = sum(d$numprec * d$hhwt),
    avg_hhsize        = weighted.mean(d$numprec, d$hhwt, na.rm = TRUE)
  )
}

all_states <- sort(unique(raw$statefip))

# Diagnostic: MIGPLAC1 is assumed to use the same FIPS state codes as
# STATEFIP for domestic origins (with separate, higher-numbered codes
# for "abroad"). Quick sanity check -- if this print shows migplac1
# values in the 1-56 range that never line up with any real STATEFIP
# value, that assumption is wrong and the state-level in-migrant
# filter above would be silently broken.
migplac1_domestic_range <- sort(unique(raw$migplac1[raw$migplac1 %in% 1:56]))
cat("Distinct MIGPLAC1 values in the 1-56 (domestic state) range:", length(migplac1_domestic_range), "\n")
cat("Distinct STATEFIP values in the extract:", length(all_states), "\n")
cat("If these two counts are wildly different, check IPUMS's MIGPLAC1 coding before trusting the state-level results.\n")

run_direction_state <- function(direction) {
  purrr::map_dfr(all_states, function(st) {
    purrr::map_dfr(YEARS, ~ compute_mover_hhsize_state(raw, st, .x, direction = direction)) %>%
      mutate(statefip = st)
  }) %>%
    relocate(statefip) %>%
    mutate(low_n_flag = n_obs < 100 & n_obs > 0)
}

results_in_state  <- run_direction_state("in")
results_out_state <- run_direction_state("out")

print(results_in_state, n = Inf)
print(results_out_state, n = Inf)

## ---------------------------------------------------------------------
## 6. OUTPUT
## ---------------------------------------------------------------------

openxlsx::write.xlsx(
  list("In-migrants" = results_in, "Out-migrants" = results_out,
       "In-migrants - State" = results_in_state, "Out-migrants - State" = results_out_state),
  file = OUTPUT_XLSX
)

cat("Done. Household size workbook:", OUTPUT_XLSX, "\n")
