## =====================================================================
## acs_headship_99metros.R
##
## Purpose:
##   Headship rate among recent immigrants (in the country < 1 year) by
##   metro by year, 2011-2024 -- the conversion factor for turning PEP's
##   international net migration (persons) into new household formation.
##
##   Filters to YRSUSA1(0-1) -- matches your IPUMS web-query design
##   exactly (RELATE x YEAR, filtered to MET2023 + YRSUSA1(0-1) +
##   YRIMMIG(1+), weighted by PERWT). Headship rate = share of that
##   population with RELATE == 1 (Head/Householder).
##
##   NOTE: this extract is UNFILTERED at the server level -- neither
##   YRSUSA1 nor YRIMMIG can be case-selected (both are numeric year
##   values, not small category sets; the API rejects case_selections
##   on them). So unlike acs_hhsize_99metros.R's extract, this one
##   downloads the full ACS population for every sample year, then
##   filters to recent immigrants in R. Expect a meaningfully larger
##   and slower download than the household-size extract.
##
##   Separate extract from acs_hhsize_99metros.R (different case-
##   selection -- recent immigrants, not movers) rather than trying to
##   combine both into one filtered extract, since IPUMS case_selections
##   only support one variable's values at a time, not an OR across two
##   different variables.
## =====================================================================

library(dplyr)
library(ipumsr)
library(purrr)
library(readxl)

## ---------------------------------------------------------------------
## 1. CONFIG
## ---------------------------------------------------------------------

## Paths are relative to the project root -- open the .Rproj first.
if (!dir.exists("inputs")) stop("Can't find the inputs folder. Open metro-household-growth-decomposition.Rproj (or setwd() to the repo root) and rerun.")
INPUT_DIR  <- "inputs"
OUTPUT_DIR <- "outputs"

PEP_DNM_PATH   <- file.path(INPUT_DIR, "Census_PEP_DNM.xlsx")  # not used for resolution anymore, kept in case other sections need it
CROSSWALK_PATH <- file.path(INPUT_DIR, "county_to_msa_key.xlsx")
TOP_METRO_PATH <- file.path(INPUT_DIR, "top_metro_list.xlsx")

YEARS <- c(2011:2019, 2021:2024)  # 2020 excluded, same as the household-size pull

OUTPUT_XLSX <- file.path(OUTPUT_DIR, "metro_headship_rate_99metros.xlsx")

USE_API <- FALSE
EXTRACT_DESCRIPTION <- "Recent immigrant headship rate, 99 metros, 2011-2024"

DDI_PATH  <- "ipums_extracts/usa_00098.xml"
DATA_PATH <- NULL

## ---------------------------------------------------------------------
## 2. RESOLVE EACH METRO TO ITS FULL UNDERLYING MSA(S)
## ---------------------------------------------------------------------
## Identical resolution logic to acs_hhsize_99metros.R -- kept as its
## own copy here (rather than a shared sourced file) so this script runs
## standalone without needing the other one to have run first.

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
## 3. GET DATA
## ---------------------------------------------------------------------

if (USE_API) {

  sample_codes <- paste0("us", YEARS, "a")

  extract_def <- define_extract_micro(
    collection  = "usa",
    description = EXTRACT_DESCRIPTION,
    samples     = sample_codes,
    variables = list(
      "YEAR", "SAMPLE", "SERIAL", "PERNUM", "RELATE", "PERWT", "MET2023", "STATEFIP", "YRIMMIG", "YRSUSA1"
      # Neither YRSUSA1 nor YRIMMIG are case-selected -- both are actual
      # numeric year/duration values, not small category sets, so they
      # don't fit the case_selections mechanism (confirmed by the API
      # itself rejecting YRSUSA1's case_selections with a 400 error).
      # Both filtered in R instead (compute_headship() already does
      # this: yrsusa1 %in% c(0, 1) and yrimmig > 0).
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
  warning(nrow(no_coverage), " metro(s) have zero rows in the extract at all. See `no_coverage`.")
  print(no_coverage %>% select(metro, metrocode))
}

## Narrow to recent immigrants once, up front. compute_headship() and
## compute_headship_state() apply these same two filters, so results are
## unchanged -- this just stops ~2,400 passes over the full extract.
raw <- raw %>%
  mutate(across(c(year, met2023, statefip, relate, yrsusa1, yrimmig), haven::zap_labels)) %>%
  filter(yrimmig > 0, yrsusa1 %in% c(0, 1))

## ---------------------------------------------------------------------
## 5. CORE FUNCTION -- headship rate, one metro x one year
## ---------------------------------------------------------------------

compute_headship <- function(df, cbsas, yr) {
  d <- df %>%
    filter(year == yr, met2023 %in% cbsas) %>%
    filter(yrsusa1 %in% c(0, 1)) %>%
    filter(yrimmig > 0)

  if (nrow(d) == 0) {
    return(tibble::tibble(year = yr, n_obs = 0, headship_rate = NA_real_))
  }

  tibble::tibble(
    year          = yr,
    n_obs         = nrow(d),
    headship_rate = weighted.mean(d$relate == 1, d$perwt, na.rm = TRUE)
  )
}

results <- metro_list %>%
  mutate(
    series = map2(
      underlying_msas, metrocode,
      function(cbsas, mcode) {
        mname <- metro_list$metro[metro_list$metrocode == mcode][1]
        map_dfr(YEARS, ~ compute_headship(raw, cbsas, .x)) %>%
          mutate(metro_name = mname, metrocode = mcode)
      }
    )
  ) %>%
  pull(series) %>%
  bind_rows() %>%
  relocate(metro_name, metrocode) %>%
  mutate(low_n_flag = n_obs < 100 & n_obs > 0)

print(results, n = Inf)

## ---------------------------------------------------------------------
## 5b. STATE-LEVEL HEADSHIP RATE -- fallback for metro-years where the
## metro-level sample is too small to trust (same n_obs < 100 threshold
## used for low_n_flag everywhere else in this pipeline). Computed for
## every state, not just states touching these 99 metros, since it's
## cheap once the extract is already downloaded and makes this sheet
## reusable on its own.
## ---------------------------------------------------------------------

compute_headship_state <- function(df, state_fip, yr) {
  d <- df %>%
    filter(year == yr, statefip == state_fip) %>%
    filter(yrsusa1 %in% c(0, 1)) %>%
    filter(yrimmig > 0)

  if (nrow(d) == 0) {
    return(tibble::tibble(year = yr, n_obs = 0, headship_rate = NA_real_))
  }

  tibble::tibble(
    year          = yr,
    n_obs         = nrow(d),
    headship_rate = weighted.mean(d$relate == 1, d$perwt, na.rm = TRUE)
  )
}

all_states <- sort(unique(raw$statefip))

results_state <- purrr::map_dfr(all_states, function(st) {
  purrr::map_dfr(YEARS, ~ compute_headship_state(raw, st, .x)) %>%
    mutate(statefip = st)
}) %>%
  relocate(statefip) %>%
  mutate(low_n_flag = n_obs < 100 & n_obs > 0)

print(results_state, n = Inf)

## ---------------------------------------------------------------------
## 6. OUTPUT
## ---------------------------------------------------------------------

openxlsx::write.xlsx(
  list("Headship Rate" = results, "Headship Rate - State" = results_state),
  file = OUTPUT_XLSX
)

cat("Done. Headship rate workbook:", OUTPUT_XLSX, "\n")
