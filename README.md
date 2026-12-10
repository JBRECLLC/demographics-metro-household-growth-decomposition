# Household Growth Decomposition — README

JBREC Demographics, Domestic Migration Barometer 2026

This repository holds the R code for breaking each metro's annual household growth (2011–2025, 131 metros) into three parts:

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

## 2. Methodology (short version)

**Net domestic household moves.** We start from the Census Bureau's county-level estimates of net domestic migration (people), summed to each metro. People are converted to households by dividing by the average household size of movers into and out of the metro, taken from the American Community Survey. We then adjust for people who don't file taxes, because the Census migration estimates lean on tax records and non-filers move at different rates than filers. The adjustment uses each state's non-filer share and non-filer moving rate. For metros spanning several states, the states are weighted by population.

**Net international household moves.** We start from county-level net international migration (people), summed to each metro, and multiply by a headship rate. For 2011–2019 the county figures are the Census Bureau's published estimates. **For 2020–2025 they are not the Census Bureau's published estimates:** they were adjusted to match JBREC's own immigration estimates before being loaded into the input file. That adjustment is done outside this code (see section 3). The headship rate is the share of recently arrived immigrants (foreign-born people who have been in the U.S. less than two years, counting everyone in the household including children) who head their own household, also from the American Community Survey.

**Local Plug.** Total household growth minus the two pieces above. It is solved for, not measured directly.

**How the survey-based rates are stabilized.** Household size and headship rate both come from survey samples, which can be thin for smaller metros. For each metro we use a three-year rolling average, pooled by sample size. If a metro's own immigrant sample falls below 100 responses in any year from 2012 to 2024, the whole series for that metro (both household size and headship rate) switches to the population-weighted average of its state(s). One-year American Community Survey data isn't available for 2020, 2011 or 2025 in this extract, so 2020 uses the average of 2019 and 2021, 2011 uses 2012, and 2025 uses 2024.

A fuller write-up of the method, including the validation work on the Local Plug, is in the separate methodology document.

---

## 3. Input files

These are in the `inputs` folder.

| File | What it is | Where it comes from |
| --- | --- | --- |
| `households.xlsx` (tab `households`) | JBREC household counts and annual change by metro; only rows with `RecType` = "A" are used | JBREC household estimates |
| `Census_PEP_DNM.xlsx` | County net domestic migration, 2011–2025 (two tabs: 2011–2020 and 2021–2025). Also supplies 2023 county population, used for state weighting | Census Bureau Population Estimates Program |
| `Census_PEP_INM.xlsx` | County net international migration, 2011–2025 (same two tabs). **Despite the file name, the 2020–2025 figures are not Census Bureau data as published:** they were adjusted to match JBREC immigration estimates before going into this file. | 2011–2019: Census Bureau Population Estimates Program. 2020–2025: Census Bureau estimates adjusted to JBREC immigration estimates in a separate file; that calculation is not part of this code |
| `top_metro_list.xlsx` | The 131 metros and their JBREC metro codes | JBREC |
| `county_to_msa_key.xlsx` | County-to-metro lookup, including metropolitan divisions and JBREC combined metros | JBREC |

Three more inputs are generated by the scripts and written to `outputs`:

| File | What it is | Created by |
| --- | --- | --- |
| `metro_mover_avg_hhsize_99metros.xlsx` | Average household size of movers in and out, by metro and by state | `acs_hhsize_99metros.R`, from American Community Survey microdata (IPUMS) |
| `metro_headship_rate_99metros.xlsx` | Recent-immigrant headship rate, by metro and by state | `acs_headship_99metros.R`, from American Community Survey microdata (IPUMS) |
| `state_nonfiler_bias_adjustment.xlsx` (tab `summary`) | Non-filer share of households and non-filer mobility ratio (trimmed to 0.70–1.30) by state, averaged over 2011–2025 | `state_nonfiler_bias_adjustment.R`, from Current Population Survey microdata (IPUMS) |

"99metros" in some file names is left over from an earlier stage; all of these now cover 131 metros.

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
- **Follow-up composition script.** In `R/followup/nonfiler_state_composition_4state.R`, the moved/didn't-move test looks for the label "Nonmover", but the survey's label is "Same house". As a result, its own move rates and mobility ratio (`state_summary` tab) are wrong. The `state_comparison` tab uses the pipeline's ratio instead and is unaffected.

