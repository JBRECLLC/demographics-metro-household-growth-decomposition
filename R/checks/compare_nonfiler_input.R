## compare_nonfiler_input.R
## ONE-TIME CHECK. The decomposition used to read a hand-prepared file,
## state_non_filer_adjustment_data.xlsx. It now reads the output of
## state_nonfiler_bias_adjustment.R directly. To see whether that switch
## changes the numbers, put a copy of the old hand-prepared file in
## inputs/ temporarily, run state_nonfiler_bias_adjustment.R, then run
## this. Delete the old file from inputs/ afterwards.

library(dplyr)
library(readxl)

as_share <- function(x) {
  if (is.character(x)) as.numeric(sub("%", "", x)) / ifelse(grepl("%", x), 100, 1) else as.numeric(x)
}

hand <- read_excel("inputs/state_non_filer_adjustment_data.xlsx")
names(hand) <- tolower(trimws(names(hand)))
hand <- hand %>% transmute(state, hand_pct = as_share(non_filer_pct),
                           hand_ratio = as.numeric(non_filer_mobility_ratio_trimmed))

script <- read_excel("outputs/state_nonfiler_bias_adjustment.xlsx", sheet = "summary") %>%
  transmute(state, script_pct = avg_pct_of_total_hhs, script_ratio = avg_mobility_ratio_trimmed)

cmp <- full_join(hand, script, by = "state") %>%
  mutate(diff_pct = script_pct - hand_pct, diff_ratio = script_ratio - hand_ratio) %>%
  arrange(desc(abs(diff_ratio)))

cat("States only in one file:", paste(cmp$state[is.na(cmp$hand_pct) | is.na(cmp$script_pct)], collapse = ", "), "\n")
cat("Largest share difference:", max(abs(cmp$diff_pct), na.rm = TRUE), "\n")
cat("Largest ratio difference:", max(abs(cmp$diff_ratio), na.rm = TRUE), "\n")
print(cmp, n = 60)
