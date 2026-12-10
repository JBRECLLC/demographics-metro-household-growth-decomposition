# Household Growth Decomposition — README

JBREC Demographics, Domestic Migration Barometer 2026

This repository holds the R code for breaking each metro's annual household growth (2011–2025, for every metro in `inputs/top_metro_list.xlsx`) into three parts:

    Total household growth = Net domestic household moves
                           + Net international household moves
                           + Local Plug

---

## 1. Where the final numbers are

**`outputs/hh_growth_decomposition_99metros_final_output.xlsx`** is the final output. It has two tabs and nothing else:

- **Final Output**: one row per metro and year.
- **Final Output - All Metros**: the same four numbers summed across all metros for each year.

| Column | Meaning |
| --- | --- |
| `metro`, `metro_code`, `year` | JBREC metro name and code; year of growth |
| `total_household_growth` | Change in the number of households from the prior year (JBREC household estimates) |
| `domestic_household_moves_net` | Households gained (or lost, if negative) from people moving in from, or out to, elsewhere in the U.S. |
| `international_household_moves_net` | Households formed by people arriving from abroad, net of departures |
| `local_plug` | Everything else: households formed or lost within the metro (young adults moving out on their own, deaths, households combining, and so on) |

The three components always add up to the total. Values are left unrounded so they sum exactly.

The same two tabs also sit at the front of the full working file, `outputs/hh_growth_decomposition_99metros.xlsx`. Every other tab in that file is a quality check or a method comparison (see section 5).

---

## 2. Methodology

### Overview

For every metro and year (2011–2025):

    Domestic household moves      = net domestic migration (people) / mover household size
                                    x non-filer adjustment
    International household moves = net international migration (people) x recent-immigrant headship rate
    Local Plug                    = total household growth - domestic - international

Each step is described below in the order the code runs it. The script that does each step is named in brackets.

### Step 1. Metro geography  [`hh_growth_decomposition_99metros.R`, section 3]

Metros and their codes come from `top_metro_list.xlsx`. Each code is matched to counties through `county_to_msa_key.xlsx`, and the type of code decides which counties a metro gets:

- **Metropolitan division code** (for example, Fort Worth or Orange County): only the counties in that division.
- **JBREC combined-metro code** (Chicago, Raleigh-Durham): every county in each metropolitan area the combination covers.
- **Metropolitan area code**: every county in that metropolitan area.

The two survey-based rates (steps 3 and 4) can't use this county detail. The American Community Survey's metro identifier (`MET2023`) only goes down to whole metropolitan areas, so a metropolitan division uses its parent area's survey data. Sibling divisions, such as Dallas and Fort Worth, therefore share the same headship rate and mover household size. Their migration figures and household growth are still their own. A few metros aren't identified in the survey's geography at all and rely entirely on state figures. With the 131-metro list these were Boulder, Kennewick, Killeen, Lexington, Savannah and Winchester.

### Step 2. Net migration in people  [`hh_growth_decomposition_99metros.R`, section 4]

- County-level net domestic migration (`DOMESTICMIG<year>` columns in `Census_PEP_DNM.xlsx`) and net international migration (`INTERNATIONALMIG<year>` columns in `Census_PEP_INM.xlsx`) are read from both tabs of each file: 2011–2020 and 2021–2025. If a year appears on both tabs, the 2011–2020 tab is used.
- County values are summed to each metro using the counties from step 1. A county is used only if it appears in both files.
- Each year covers July 1 of the prior year to July 1 of that year, as in the Census Bureau's population estimates.
- International migration for 2020–2025 is JBREC-adjusted, not the Census Bureau's published figures (see section 3).

### Step 3. Mover household size  [`acs_hhsize_99metros.R`]

Source: American Community Survey one-year samples from IPUMS, 2011–2019 and 2021–2024. There is no standard 2020 sample.

- **Who counts:** household heads (`RELATE` = 1) who moved in the past year (`MIGRATE1` = 2, 3 or 4).
- **In-movers:** current metro (`MET2023`) is the metro, and the metro a year ago (`MIGMET23`) is not. This includes households that lived abroad a year ago; see section 7.
- **Out-movers:** metro a year ago is the metro, and the current metro is not.
- **Household size:** the average of `NUMPREC` (people in the household), weighted by household weight (`HHWT`), computed separately for in-movers and out-movers.
- **Combined size:** the in-mover and out-mover averages are blended, weighted by the estimated number of people in each group (the weighted total of `NUMPREC × HHWT`).
- **Sample size:** the unweighted number of in-mover plus out-mover households, used in step 5.
- **State version:** the same calculation by state, using current state (`STATEFIP`) and state a year ago (`MIGPLAC1`).

### Step 4. Recent-immigrant headship rate  [`acs_headship_99metros.R`]

Source: the same survey years as step 3.

- **Who counts:** everyone born abroad (`YRIMMIG` > 0) who has been in the U.S. less than two years (`YRSUSA1` = 0 or 1), of any age, children included.
- **Rate:** the share of those people who head a household (`RELATE` = 1), weighted by person weight (`PERWT`). Children are included because the rate is multiplied by all international migrants, whatever their age.
- **Sample size:** the unweighted number of recent immigrants, used in step 5.
- **State version:** the same calculation by state (`STATEFIP`).

### Step 5. Filling gaps, smoothing and the state fallback  [`hh_growth_decomposition_99metros.R`, sections 5–7b]

Steps 3 and 4 produce yearly values that can be missing or based on small samples. Both are processed the same way.

1. **Fill missing years.** 2020 = average of 2019 and 2021. 2011 = 2012 and 2025 = 2024, where missing. A filled year carries its donor year's sample size; for 2020 that's the smaller of 2019 and 2021.
2. **Choose own data or state data, once per metro.** If a metro's headship sample is under 100 people, or missing, in any year from 2012 to 2024, the metro uses state data for every year. That applies to both household size and headship rate, so a metro never mixes its own data for one with state data for the other. Otherwise it uses its own data for both.
3. **Three-year rolling average (own-data metros).** For each year from 2012 to 2024, the value is the average of that year and the two years either side, weighted by sample size. That's the same as pooling the three years' survey responses: sum of (value × sample size) ÷ sum of sample sizes. The ends of the range use the nearest full window, so 2012 uses 2012–2014 and 2024 uses 2022–2024. Then 2011 = the smoothed 2012 value, 2025 = the smoothed 2024 value, and 2020 = the average of the smoothed 2019 and 2021 values.
4. **State data (state-data metros).** Each state's yearly series is filled and smoothed exactly as in sub-steps 1 and 3. A metro then takes a population-weighted average of its states' smoothed values. The weights are each state's share of the metro's population in 2023, from county population estimates (`POPESTIMATE2023` in `Census_PEP_DNM.xlsx`), held fixed across years. A metro in a single state simply uses that state's value.

### Step 6. Non-filer adjustment  [`state_nonfiler_bias_adjustment.R`; applied in `hh_growth_decomposition_99metros.R`, sections 7–8]

The Census Bureau's domestic migration estimates for people under 65 rely on tax returns, so they can miss households that don't file. This step estimates, by state, what share of households are under-65 non-filers and how often they move compared with filers.

Source: Current Population Survey, Annual Social and Economic Supplement (ASEC), from IPUMS, survey years 2011–2025.

- **Unit:** household heads (`RELATE` = 101), weighted by household weight (`ASECWTH`).
- **2014:** only the panel that got the traditional income questions (`HFLAG` = 0). The 2014 survey split its sample into two separately weighted panels, and using both would count that year twice.
- **Filers and non-filers:** among heads under 65, filers are `FILESTAT` 1–5 and non-filers are `FILESTAT` 6.
- **Moves:** among households that didn't live abroad a year ago (`MIGRATE1` = 1, 3, 4 or 5), a household counts as moved if it crossed a county or state line (`MIGRATE1` = 4 or 5). Moves within a county don't count.
- **For each state and year:**
  - Move rate = weighted moved households ÷ weighted households counted, computed for filers and for non-filers.
  - Mobility ratio = non-filer move rate ÷ filer move rate.
  - Non-filer share = weighted under-65 non-filer households (the same households counted for the move rate) ÷ weighted households with heads of any age.
- **For each state:** the plain average of the 15 yearly values, for both the ratio and the share. The averaged ratio is then capped to between 0.70 and 1.30.
- **For each metro:** a population-weighted average across its states, using the same 2023 weights as step 5.

### Step 7. Household moves  [`hh_growth_decomposition_99metros.R`, section 8]

With *s* = the metro's non-filer share and *r* = its mobility ratio:

    Domestic household moves (before adjustment) = net domestic migration / mover household size
    Domestic household moves (net)               = before adjustment x [ s x r + (1 - s) ]
    International household moves (net)          = net international migration x headship rate

The adjustment scales the non-filer share of moves by how often non-filers move compared with filers. For example, with *s* = 0.07 and *r* = 1.30, domestic household moves rise by 2.1%.

### Step 8. Total household growth and the Local Plug  [`hh_growth_decomposition_99metros.R`, section 9]

- Total household growth is `HHChg` from the `households` tab of `households.xlsx`, using only rows with `RecType` = "A".
- Local Plug = total household growth − domestic household moves (net) − international household moves (net).

The Local Plug is a remainder, so the three parts add to the total by construction. Anything not captured by the two migration estimates ends up in it, including errors in those estimates.

A fuller write-up, including the validation work on the Local Plug, is in the separate methodology document.

---

## 3. Input files

### Files in `inputs/` (committed to the repo)

| File | What it is | Source |
| --- | --- | --- |
| `Census_PEP_DNM.xlsx` | **Net domestic migration by county.** "PEP" is the Census Bureau's Population Estimates Program; "DNM" is net domestic migration. The script reads the `DOMESTICMIG<year>` columns: people moving into a county from elsewhere in the U.S. minus people leaving it for elsewhere in the U.S., each year July 1 to June 30. The 2021–2025 tab also supplies `POPESTIMATE2023` (county population on July 1, 2023), used to weight states within a metro. Two tabs: 2011–2020 and 2021–2025. | Census Bureau county population totals and components of change. 2011–2020: the 2010s series, [County Population Totals: 2010–2020](https://www.census.gov/programs-surveys/popest/technical-documentation/research/evaluation-estimates/2020-evaluation-estimates/2010s-counties-total.html) (file `CO-EST2020-alldata`). 2021–2025: [County Population Totals and Components of Change: 2020–2025](https://www.census.gov/data/tables/time-series/demo/popest/2020s-counties-total.html) (file `CO-EST2025-alldata`, Vintage 2025). Column definitions: [file layouts](https://www.census.gov/programs-surveys/popest/technical-documentation/file-layouts.html). |
| `Census_PEP_INM.xlsx` | **Net international migration by county.** "INM" is net international migration: the `INTERNATIONALMIG<year>` columns, people arriving from abroad minus people leaving for abroad, same years and tabs. **Despite the file name, the 2020–2025 figures are not Census Bureau data as published:** they were adjusted to match JBREC immigration estimates before going into this file. | 2011–2019: the same Census Bureau files as above. 2020–2025: Census Bureau figures adjusted to JBREC immigration estimates in a separate file; that adjustment is not part of this code. |
| `households.xlsx` (tab `households`) | Household counts (`Households`) and annual change in households (`HHChg`) by metro. Only rows with `RecType` = "A" are used. | JBREC household estimates (internal). |
| `top_metro_list.xlsx` | The metros to run (`Metro`) and their JBREC metro codes (`Metrocode`). Changing this list only requires rerunning the decomposition, as long as every metro was in the list when the two American Community Survey scripts last ran. | JBREC (internal). |
| `county_to_msa_key.xlsx` | County-to-metro lookup: county code (`FIPS`), state code (`StateCode`), metropolitan area (`MSA`), metropolitan division (`MDivision`) and JBREC combined-metro code (`JBREC_Special`). | JBREC (internal), based on the Office of Management and Budget's metropolitan area definitions. |

The code doesn't download the two Census files; they were prepared outside this code from the Census Bureau files above. Each new Census Bureau release (vintage) revises the whole 2020s series, so the 2021–2025 tab should be replaced with the new release when updating. The vintage used for the 2011–2020 tab should be confirmed by whoever built the files.

### Survey data downloaded by the scripts (not committed)

Three scripts request survey microdata directly from IPUMS through its API, using the `ipumsr` package. Each one defines the extract (samples and variables) in code, submits it, waits for IPUMS to build it, downloads it to `ipums_extracts/` and reads it. Because the extract definition is in the code, anyone with an IPUMS account can rebuild the same data. The raw downloads are large (one is about 0.5 GB compressed), so they stay out of git, and only the scripts' summarized outputs are committed.

| Script | Survey | Samples | Variables requested |
| --- | --- | --- | --- |
| `R/acs_hhsize_99metros.R` | American Community Survey one-year samples, from [IPUMS USA](https://usa.ipums.org/usa/) | 2011–2019, 2021–2024 | `YEAR`, `SAMPLE`, `SERIAL`, `PERNUM`, `RELATE`, `NUMPREC`, `HHWT`, `PERWT`, `MET2023`, `MIGMET23`, `STATEFIP`, `MIGPLAC1`, `MIGRATE1` (restricted to movers on the IPUMS side) |
| `R/acs_headship_99metros.R` | American Community Survey one-year samples, from [IPUMS USA](https://usa.ipums.org/usa/) | 2011–2019, 2021–2024 | `YEAR`, `SAMPLE`, `SERIAL`, `PERNUM`, `RELATE`, `PERWT`, `MET2023`, `STATEFIP`, `YRIMMIG`, `YRSUSA1` (full population; the recent-immigrant filter is applied in R) |
| `R/state_nonfiler_bias_adjustment.R` | Current Population Survey, Annual Social and Economic Supplement (ASEC), from [IPUMS CPS](https://cps.ipums.org/cps/) | March supplements 2011–2025 | `STATEFIP`, `YEAR`, `AGE`, `RELATE`, `FILESTAT`, `MIGRATE1`, `ASECWTH`, `HFLAG` |

Variable definitions are on the IPUMS sites; search a variable name in the variable browser. Running these scripts needs an IPUMS account and API key ([IPUMS API documentation](https://developer.ipums.org/)).

To rerun a script without downloading again, set `USE_API <- FALSE` and point `DDI_PATH` at the `.xml` file in `ipums_extracts/`. The two American Community Survey scripts support this.

### Files the scripts generate (in `outputs/`)

| File | What it is | Created by |
| --- | --- | --- |
| `metro_mover_avg_hhsize_99metros.xlsx` | Average household size of movers in and out, by metro and by state, with sample sizes | `acs_hhsize_99metros.R` |
| `metro_headship_rate_99metros.xlsx` | Recent-immigrant headship rate, by metro and by state, with sample sizes | `acs_headship_99metros.R` |
| `state_nonfiler_bias_adjustment.xlsx` (tab `summary`) | Non-filer share of households and non-filer mobility ratio (capped to 0.70–1.30) by state, averaged over 2011–2025 | `state_nonfiler_bias_adjustment.R` |

"99metros" in some file names is left over from an earlier stage. The files cover every metro in `top_metro_list.xlsx`.

---

## 4. How to run

Open `metro-household-growth-decomposition.Rproj` in RStudio. Every script uses paths relative to the project folder, so they only work from there.

Run `run_all.R`, or run the scripts in this order:

1. `R/acs_hhsize_99metros.R`: mover household size
2. `R/acs_headship_99metros.R`: recent-immigrant headship rate
3. `R/state_nonfiler_bias_adjustment.R`: state non-filer adjustment
4. `R/hh_growth_decomposition_99metros.R`: the decomposition. Writes the final output file and the full working file to `outputs`.

Steps 1–3 download survey data through the IPUMS API and need an IPUMS API key (`ipumsr::set_ipums_api_key("your-key", save = TRUE)`, once per machine). Downloads go to `ipums_extracts`. If their outputs are already current, you can skip them.

R packages: `dplyr`, `tidyr`, `purrr`, `readxl`, `openxlsx`, `ipumsr`, `haven`, `tidyverse` and `matrixStats`.

### Repository layout

```
metro-household-growth-decomposition/
├── metro-household-growth-decomposition.Rproj
├── README.md
├── run_all.R
├── R/
│   ├── acs_hhsize_99metros.R
│   ├── acs_headship_99metros.R
│   ├── state_nonfiler_bias_adjustment.R
│   ├── hh_growth_decomposition_99metros.R
│   ├── checks/compare_nonfiler_input.R       # one-time check against the old hand-made non-filer file (section 7)
│   └── followup/nonfiler_state_composition_4state.R   # filer vs. non-filer profile; not part of the pipeline
├── inputs/          # source data
├── outputs/         # everything the scripts write
└── ipums_extracts/  # IPUMS downloads, not in git (large, re-downloadable)
```

---

## 5. What is final output and what is QA/QC

### In `hh_growth_decomposition_99metros.xlsx`

| Tab | Type | What it is for |
| --- | --- | --- |
| Final Output | **Final** | Total growth and its three components, by metro and year |
| Final Output - All Metros | **Final** | The same, summed across metros by year |
| Metro Review Summary | QA/QC | One row per metro: does it need a closer look, and why |
| Publish Review | QA/QC | Short list of metros to review before publishing, with a suggested first year |
| Start Year Scenarios | QA/QC | How many metros have a data break if every metro starts in the same year |
| Start Year By Metro | QA/QC | Which start years each metro fails, and by how much |
| Decomposition | QA/QC (working detail) | Final numbers plus every intermediate input, flag and test score. Use the Final Output tab for the numbers themselves. |
| Yearly Rollup | QA/QC | All-metro totals by year, plus national-level checks |
| Flag Definitions | QA/QC | Plain-language explanation of every quality flag |
| State Weighting | Supporting detail | Population-weighted non-filer factors used for each metro |
| Headship Rate Options | Comparison only | Four alternative ways of estimating the headship rate, side by side. Does not feed the final numbers. |
| Household Size Options | Comparison only | Same, for mover household size. Does not feed the final numbers. |


### In `hh_growth_decomposition_99metros.R`

Each section header in the script is tagged:

- **[CORE]**, sections 1–7b, 8 and 9: produce the final numbers.
- **[COMPARISON]**, sections 7d and 7e: build the two "Options" tabs. They don't change the final numbers.
- **[QA/QC]**, sections 10–14a: quality flags and review lists. They don't change any number.
- **[OUTPUT]**, section 15: writes the files.

Skipping every section that isn't [CORE] leaves the final numbers unchanged.

---

## 6. Things to know

- Net international migration for 2020–2025 is JBREC-adjusted, not the Census Bureau's published figures. The R code reads the adjusted numbers as given and does not perform or document the adjustment, so totals for those years won't match the Census Bureau's own release.
- The final output includes every year, 2011–2025, for every metro. The QA/QC tabs suggest a later start year for some metros and flag others for review, but the script does not drop or change any values based on those checks. Decisions about which metro-years to publish were made in a separate manual review.
- A blank value in the final output means an input was missing for that metro and year (for example, no household change reported). The script prints a warning when this happens.

---

## 7. Open items

- **Non-filer adjustment now comes from the script.** The decomposition previously read a hand-prepared file, `state_non_filer_adjustment_data.xlsx`, built from an older Excel version of the same calculation. It now reads `outputs/state_nonfiler_bias_adjustment.xlsx` directly. Compared state by state (`R/checks/compare_nonfiler_input.R`), non-filer shares moved by less than half a percentage point. Mobility ratios moved by less than 0.1 in most states and by up to 0.24 in seven states (Maine, Oklahoma, Nebraska, Michigan, Arizona, Alabama, Kansas). The 20 states at the 0.70 or 1.30 limit didn't change. The differences trace to 2014, which the script handles differently (see the script's notes on the 2014 split sample). The effect on domestic household moves is about 1.5% at most.
- **2021 and 2022 non-filer data.** In the 2021 and 2022 survey years, the non-filer share of households drops to about 1.2–1.3%, against 6–9% in every other year. In those two years, 20 and 35 states respectively show zero non-filer movers, which gives a mobility ratio of 0. Both years still count in the 15-year averages, which pulls the averages down. This affected the old hand-prepared file too. Dropping these years (and possibly 2014) from the averages would change the method, so it hasn't been done.
- **Abroad movers in household size.** `acs_hhsize_99metros.R` counts households that lived abroad a year ago as in-movers, so the in-mover household size used for domestic migration includes some new immigrant households. Restricting it to moves within the U.S. would change the numbers, so it hasn't been changed yet.

