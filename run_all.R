## run_all.R -- runs the full pipeline in order from a clean session.
## Open metro-household-growth-decomposition.Rproj first so paths resolve.
## Steps 1-3 submit IPUMS extracts (needs an IPUMS API key) and can take a
## while; skip them if their outputs in outputs/ are already current.

steps <- c(
  "R/acs_hhsize_99metros.R",              # 1. mover household size (ACS)
  "R/acs_headship_99metros.R",            # 2. recent-immigrant headship rate (ACS)
  "R/state_nonfiler_bias_adjustment.R",   # 3. state non-filer share + mobility ratio (CPS ASEC)
  "R/hh_growth_decomposition_99metros.R"  # 4. the decomposition -> final output
)

for (s in steps) {
  cat("\n====", s, "====\n")
  source(s, local = new.env())
}
