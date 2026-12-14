# ============================================================================
# STOT-RE IVIVE: REPRODUCIBLE PUBLICATION ANALYSIS
# Manuscript-aligned three-PBTK comparison, eight figures and four tables
# ============================================================================
#
# Primary factors:
#   3 bioactivity PODs: Median, P05, Minimum
#   3 kinetic approaches: Complete defaults, Partial parameters, OPERA-informed
#   2 internal-dose metrics: Cmax overall, AUC-derived average concentration
#
# Primary cohort:
#   Chemicals with successful, complete simulations in ALL THREE kinetic workbooks.
#
# Main outputs:
#   Figures 1-8 in manuscript order (PNG, 600 dpi, uniform 16-inch width).
#   Three detailed analysis workbooks plus one four-sheet supplementary workbook.
#   Centered confusion matrices and overprediction retained as Excel results.
#   No exploratory or unreported figures are generated.
#
# The script performs no automatic final model selection.
# ============================================================================

rm(list = ls(all.names = TRUE))

# ----------------------------------------------------------------------------
# 0. PACKAGES
# ----------------------------------------------------------------------------

required_packages <- c(
  "readxl", "dplyr", "tidyr", "stringr", "purrr",
  "ggplot2", "patchwork", "scales", "openxlsx"
)

missing_packages <- required_packages[
  !vapply(required_packages, requireNamespace, logical(1), quietly = TRUE)
]

if (length(missing_packages) > 0L) {
  stop(
    "Install the following package(s) before running the script: ",
    paste(missing_packages, collapse = ", ")
  )
}

library(readxl)
library(dplyr)
library(tidyr)
library(stringr)
library(purrr)
library(ggplot2)
library(patchwork)
library(scales)
library(openxlsx)

# ----------------------------------------------------------------------------
# 1. FILE PATHS AND SETTINGS
# ----------------------------------------------------------------------------

# Set STOT_RE_PROJECT_DIR to your project folder before running, or use
# the original project directory below. Input files belong in Input_Final/.
working_dir <- Sys.getenv(
  "STOT_RE_PROJECT_DIR",
  unset = "C:/Users/DemuthP/OneDrive - BASF/Demuth_Ablage/R_Studio/ECHA-TC_forpubl"
)

input_dir <- file.path(
  working_dir,
  "Input_Final"
)

toxicodynamic_file <- file.path(
  input_dir,
  "IVIVE_PBTK_output_repeated_ac50_combined_with_AC50_summary.xlsx"
)

# Fallback if the TD workbook is stored in the project root.
if (!file.exists(toxicodynamic_file)) {
  toxicodynamic_file <- file.path(
    working_dir,
    "IVIVE_PBTK_output_repeated_ac50_combined_with_AC50_summary.xlsx"
  )
}

opera_tk_file <- file.path(
  input_dir,
  "httk_results_rat_pbtk_cmax_validated_with_OPERA.xlsx"
)

partial_tk_file <- file.path(
  input_dir,
  "httk_results_rat_pbtk_cmax_validated_without.xlsx"
)

complete_default_tk_file <- file.path(
  input_dir,
  "httk_results_rat_pbtk_cmax_validated_withoutall.xlsx"
)

output_dir <- file.path(
  working_dir,
  "Results_Three_PBTK_Parameterisations"
)

if (!dir.exists(output_dir)) {
  dir.create(output_dir, recursive = TRUE, showWarnings = FALSE)
}

output_workbook <- file.path(
  output_dir,
  "STOT_RE_publication_01_Primary.xlsx"
)

# Input worksheets.
toxicodynamic_sheet <- 1
tk_results_sheet <- "httk_results"
tk_input_sheet <- "input_data"

# TD column names.
dtxsid_column <- "DTXSID"
classification_column <- "Notified Classification Code(s)"
median_ac50_column <- "Median_AC50"
p05_ac50_column <- "P5_AC50"
minimum_ac50_column <- "Min_AC50"

# Analysis settings.
reference_oral_dose_mgkg <- 1
bootstrap_replicates <- 1000L
bootstrap_seed <- 20261122L
minimum_group_n <- 3L
strict_publication_cohort <- TRUE
expected_class_counts <- c("H372" = 137L, "H373" = 234L, "No Class." = 388L)
figure_dpi <- 600

kinetic_approach_levels <- c(
  "Complete default kinetics",
  "Partly parameterized kinetics",
  "OPERA-informed kinetics"
)

kinetic_approach_short <- c(
  "Complete default kinetics" = "Complete defaults",
  "Partly parameterized kinetics" = "Partial parameters",
  "OPERA-informed kinetics" = "OPERA-informed"
)

# Publication-specific plotting order for Figures 03, 04, 12 and S01.
# The analytical factor order is intentionally left unchanged elsewhere.
kinetic_approach_plot_levels <- c(
  "OPERA-informed kinetics",
  "Complete default kinetics",
  "Partly parameterized kinetics"
)

pod_levels <- c(
  "Median",
  "P05",
  "Minimum"
)

dose_metric_levels <- c(
  "Cmax overall",
  "AUC-derived average"
)

stot_group_levels <- c(
  "H372",
  "H373",
  "No Class."
)

comparison_levels <- c(
  "H372 vs No Class.",
  "H373 vs No Class."
)

approach_colours <- c(
  "Complete default kinetics" = "#BDBDBD",
  "Partly parameterized kinetics" = "#6F6F6F",
  "OPERA-informed kinetics" = "#0072B2"
)

group_colours <- c(
  "H372" = "#C43C39",
  "H373" = "#E69F00",
  "No Class." = "#7A7A7A"
)

metric_shapes <- c(
  "Cmax overall" = 21,
  "AUC-derived average" = 24
)

# H-codes excluded from the No-Class comparator.
no_class_hcodes <- unique(c(
  "H300", "H301", "H302", "H303",
  "H310", "H311", "H312", "H313",
  "H330", "H331", "H332", "H333",
  "H340", "H341",
  "H350", "H351",
  "H360", "H361", "H362",
  "H370", "H371",
  "H372", "H373"
))

# ----------------------------------------------------------------------------
# 2. VALIDATE INPUT FILES
# ----------------------------------------------------------------------------

for (file in c(
  toxicodynamic_file,
  complete_default_tk_file,
  partial_tk_file,
  opera_tk_file
)) {
  if (!file.exists(file)) {
    stop("Required input file does not exist: ", file)
  }
}

# ----------------------------------------------------------------------------
# 3. GENERAL HELPERS
# ----------------------------------------------------------------------------

normalize_dtxsid <- function(x) {
  out <- str_extract(
    str_to_upper(str_trim(as.character(x))),
    "DTXSID\\d+"
  )
  out[out == ""] <- NA_character_
  out
}

as_numeric_clean <- function(x) {
  suppressWarnings(as.numeric(as.character(x)))
}

is_success_status <- function(x) {
  y <- str_to_lower(str_squish(as.character(x)))
  !is.na(y) & y %in% c(
    "ok", "success", "successful", "completed", "complete"
  )
}

safe_numeric_median <- function(x) {
  x <- x[!is.na(x) & is.finite(x)]
  if (length(x) == 0L) NA_real_ else median(x)
}

safe_numeric_min <- function(x) {
  x <- x[!is.na(x) & is.finite(x)]
  if (length(x) == 0L) NA_real_ else min(x)
}

safe_numeric_max <- function(x) {
  x <- x[!is.na(x) & is.finite(x)]
  if (length(x) == 0L) NA_real_ else max(x)
}

safe_relative_range <- function(x) {
  x <- x[!is.na(x) & is.finite(x)]
  if (length(x) <= 1L) return(0)
  denominator <- max(abs(median(x)), .Machine$double.eps)
  (max(x) - min(x)) / denominator
}

safe_geometric_mean <- function(x) {
  x <- x[!is.na(x) & is.finite(x) & x > 0]
  if (length(x) == 0L) return(NA_real_)
  exp(mean(log(x)))
}

safe_geometric_sd <- function(x) {
  x <- x[!is.na(x) & is.finite(x) & x > 0]
  if (length(x) < 2L) return(NA_real_)
  exp(sd(log(x)))
}

q_or_na <- function(x, probability) {
  x <- x[!is.na(x) & is.finite(x)]
  if (length(x) == 0L) return(NA_real_)
  as.numeric(
    quantile(x, probs = probability, names = FALSE, type = 7)
  )
}

calculate_auc <- function(score, outcome) {
  valid <- !is.na(score) & is.finite(score) & !is.na(outcome)
  score <- score[valid]
  outcome <- as.character(outcome[valid])

  positive <- score[outcome == "Positive"]
  negative <- score[outcome == "No Class."]

  n_positive <- length(positive)
  n_negative <- length(negative)

  if (n_positive == 0L || n_negative == 0L) {
    return(NA_real_)
  }

  ranks <- rank(c(positive, negative), ties.method = "average")
  rank_sum_positive <- sum(ranks[seq_len(n_positive)])
  u_positive <- rank_sum_positive - n_positive * (n_positive + 1) / 2

  as.numeric(u_positive / (n_positive * n_negative))
}

power_of_ten_labels <- function(x) {
  parse(
    text = paste0(
      "10^",
      as.integer(round(log10(x)))
    )
  )
}

# Publication typography (points). Applied at export to every figure, including
# nested patchwork panels. Existing colours, scales and layouts are preserved.
publication_font <- list(
  base = 16,
  title = 19,
  subtitle = 15,
  axis_title = 16,
  axis_text = 14,
  strip = 14,
  legend_title = 14,
  legend_text = 13,
  caption = 12,
  annotation_scale = 1.25
)

publication_theme <- theme(
  text = element_text(size = publication_font$base),
  plot.title = element_text(size = publication_font$title),
  plot.subtitle = element_text(size = publication_font$subtitle),
  axis.title = element_text(size = publication_font$axis_title),
  axis.text = element_text(size = publication_font$axis_text),
  strip.text = element_text(size = publication_font$strip),
  legend.title = element_text(size = publication_font$legend_title),
  legend.text = element_text(size = publication_font$legend_text),
  plot.caption = element_text(size = publication_font$caption)
)

apply_publication_typography <- function(plot_object) {
  # Recursively process patchwork child plots. Their existing scales, legends,
  # facet structure and colours are not modified.
  if (inherits(plot_object, "patchwork") &&
      length(plot_object$patches$plots) > 0L) {
    plot_object$patches$plots <- lapply(
      plot_object$patches$plots, apply_publication_typography
    )
  }
  # Preserve figure-level titles/captions and modify text sizes only.
  plot_object <- plot_object + publication_theme
  for (i in seq_along(plot_object$layers)) {
    geom_name <- class(plot_object$layers[[i]]$geom)[1]
    if (geom_name %in% c("GeomText", "GeomLabel")) {
      old_size <- plot_object$layers[[i]]$aes_params$size
      if (is.null(old_size)) old_size <- 3.5
      plot_object$layers[[i]]$aes_params$size <-
        old_size * publication_font$annotation_scale
    }
  }
  plot_object
}

# Export PNG only; the established figure aesthetics and 600-dpi settings remain.
# Export all figures at the SAME physical width. When inserted into Word at
# identical widths, typography will therefore have a consistent apparent size.
# Heights remain figure-specific to avoid compressing multi-panel layouts.
publication_export_width_in <- 16

save_plot_formats <- function(plot_object, file_stem, width, height) {
  plot_object <- apply_publication_typography(plot_object)

  width <- publication_export_width_in
  height <- max(height, 7.5)

  # Shorten text on the most crowded two-panel figure. Detailed definitions
  # belong in its manuscript caption, not in the plot area.
  if (file_stem == "Figure_07_Overprediction_vs_Underprediction") {
    plot_object <- plot_object +
      labs(
        title = "STOT-RE classification errors",
        subtitle = "Overprediction and underprediction",
        x = "Misclassified chemicals (%)",
        caption = paste0(
          "Overprediction: No Class. predicted H372/H373 (n = 388).\n",
          "Underprediction: H372/H373 predicted No Class. (n = 371)."
        )
      )
  }

  plot_object <- plot_object +
    theme(
      plot.margin = margin(
        t = 18, r = 38, b = 22, l = 20, unit = "pt"
      )
    )

  path <- file.path(output_dir, paste0(file_stem, ".png"))
  ggsave(
    filename = path,
    plot = plot_object,
    width = width,
    height = height,
    units = "in",
    dpi = figure_dpi,
    bg = "white",
    limitsize = FALSE
  )

  tibble(
    Format = "PNG",
    File = basename(path),
    Path = path
  )
}

# ----------------------------------------------------------------------------
# 4. READ TD DATA AND HANDLE DUPLICATED DTXSIDs
# ----------------------------------------------------------------------------

td_raw <- read_excel(
  toxicodynamic_file,
  sheet = toxicodynamic_sheet
)

required_td_columns <- c(
  dtxsid_column,
  classification_column,
  median_ac50_column,
  p05_ac50_column,
  minimum_ac50_column,
  "n_tested_assays",
  "n_active_assays"
)

missing_td_columns <- setdiff(required_td_columns, names(td_raw))

if (length(missing_td_columns) > 0L) {
  stop(
    "The TD workbook is missing required columns: ",
    paste(missing_td_columns, collapse = ", ")
  )
}

td_data_raw <- td_raw %>%
  mutate(
    SourceRow_TD = row_number() + 1L,
    DTXSID = normalize_dtxsid(.data[[dtxsid_column]]),
    Classification = as.character(.data[[classification_column]]),
    Median_AC50_uM = as_numeric_clean(.data[[median_ac50_column]]),
    P05_AC50_uM = as_numeric_clean(.data[[p05_ac50_column]]),
    Minimum_AC50_uM = as_numeric_clean(.data[[minimum_ac50_column]]),
    N_Tested_Assays = as_numeric_clean(.data[["n_tested_assays"]]),
    N_Active_Assays = as_numeric_clean(.data[["n_active_assays"]])
  ) %>%
  filter(!is.na(DTXSID))

# Audit duplicated DTXSIDs before aggregation.
td_duplicate_audit <- td_data_raw %>%
  group_by(DTXSID) %>%
  summarise(
    N_Source_Rows = n(),
    Source_Rows = paste(SourceRow_TD, collapse = "; "),
    Classification_Strings = {
      values <- unique(
        Classification[!is.na(Classification) & Classification != ""]
      )
      if (length(values) == 0L) NA_character_ else paste(values, collapse = " || ")
    },
    Median_AC50_Min = safe_numeric_min(Median_AC50_uM),
    Median_AC50_Max = safe_numeric_max(Median_AC50_uM),
    Median_AC50_Relative_Range = safe_relative_range(Median_AC50_uM),
    P05_AC50_Min = safe_numeric_min(P05_AC50_uM),
    P05_AC50_Max = safe_numeric_max(P05_AC50_uM),
    P05_AC50_Relative_Range = safe_relative_range(P05_AC50_uM),
    Minimum_AC50_Min = safe_numeric_min(Minimum_AC50_uM),
    Minimum_AC50_Max = safe_numeric_max(Minimum_AC50_uM),
    Minimum_AC50_Relative_Range = safe_relative_range(Minimum_AC50_uM),
    .groups = "drop"
  ) %>%
  filter(N_Source_Rows > 1L)

# Collapse to one chemical-level record per DTXSID.
td_data <- td_data_raw %>%
  group_by(DTXSID) %>%
  summarise(
    SourceRow_TD = min(SourceRow_TD),
    TD_Duplicate_Count = n(),
    Classification = {
      values <- unique(
        Classification[!is.na(Classification) & Classification != ""]
      )
      if (length(values) == 0L) NA_character_ else paste(values, collapse = ";")
    },
    Median_AC50_uM = safe_numeric_median(Median_AC50_uM),
    P05_AC50_uM = safe_numeric_median(P05_AC50_uM),
    Minimum_AC50_uM = safe_numeric_median(Minimum_AC50_uM),
    N_Tested_Assays = safe_numeric_median(N_Tested_Assays),
    N_Active_Assays = safe_numeric_median(N_Active_Assays),
    .groups = "drop"
  ) %>%
  arrange(DTXSID) %>%
  mutate(ChemID = row_number()) %>%
  select(
    ChemID,
    DTXSID,
    SourceRow_TD,
    TD_Duplicate_Count,
    Classification,
    Median_AC50_uM,
    P05_AC50_uM,
    Minimum_AC50_uM,
    N_Tested_Assays,
    N_Active_Assays
  )

if (anyDuplicated(td_data$DTXSID) > 0L) {
  stop("Internal error: duplicate DTXSIDs remain after TD aggregation.")
}

message(
  "TD duplicate handling completed: ",
  nrow(td_duplicate_audit),
  " duplicated DTXSIDs collapsed; unique TD chemicals = ",
  nrow(td_data),
  "."
)

# ----------------------------------------------------------------------------
# 5. ASSIGN STOT-RE GROUPS
# ----------------------------------------------------------------------------

all_hcodes <- td_data %>%
  select(ChemID, DTXSID, Classification) %>%
  separate_rows(Classification, sep = ";") %>%
  mutate(
    HCode = str_extract(str_trim(Classification), "H\\d{3}")
  ) %>%
  filter(!is.na(HCode)) %>%
  distinct(ChemID, DTXSID, HCode)

classified_health_ids <- all_hcodes %>%
  filter(HCode %in% no_class_hcodes) %>%
  distinct(ChemID) %>%
  pull(ChemID)

stot_membership <- bind_rows(
  all_hcodes %>%
    filter(HCode %in% c("H372", "H373")) %>%
    mutate(
      Group_Order = if_else(HCode == "H372", 1L, 2L)
    ) %>%
    arrange(ChemID, Group_Order) %>%
    group_by(ChemID) %>%
    slice_head(n = 1L) %>%
    ungroup() %>%
    transmute(
      ChemID,
      DTXSID,
      Group = HCode,
      Group_Order
    ),

  td_data %>%
    filter(!ChemID %in% classified_health_ids) %>%
    transmute(
      ChemID,
      DTXSID,
      Group = "No Class.",
      Group_Order = 3L
    )
) %>%
  distinct(ChemID, .keep_all = TRUE) %>%
  mutate(
    Group = factor(Group, levels = stot_group_levels)
  )

# ----------------------------------------------------------------------------
# 6. READ BOTH PBTK WORKBOOKS
# ----------------------------------------------------------------------------

read_pbtk_workbook <- function(file, approach_label) {
  results <- read_excel(file, sheet = tk_results_sheet)
  inputs <- read_excel(file, sheet = tk_input_sheet)

  required_result_columns <- c(
    "DTXSID",
    "simulation_days",
    "cmax_overall_mgL",
    "auc_model_output",
    "status"
  )

  required_input_columns <- c(
    "DTXSID",
    "MW"
  )

  missing_result_columns <- setdiff(
    required_result_columns,
    names(results)
  )

  missing_input_columns <- setdiff(
    required_input_columns,
    names(inputs)
  )

  if (length(missing_result_columns) > 0L) {
    stop(
      basename(file),
      " is missing result columns: ",
      paste(missing_result_columns, collapse = ", ")
    )
  }

  if (length(missing_input_columns) > 0L) {
    stop(
      basename(file),
      " is missing input columns: ",
      paste(missing_input_columns, collapse = ", ")
    )
  }

  input_lookup <- inputs %>%
    transmute(
      DTXSID = normalize_dtxsid(DTXSID),
      MW_g_mol = as_numeric_clean(MW)
    ) %>%
    filter(!is.na(DTXSID)) %>%
    group_by(DTXSID) %>%
    summarise(
      MW_g_mol = safe_numeric_median(MW_g_mol),
      .groups = "drop"
    )

  # If duplicate kinetic rows exist, retain a successful complete row in
  # preference to an unsuccessful row, then the first row after sorting.
  prepared_results <- results %>%
    transmute(
      SourceRow_TK = row_number() + 1L,
      DTXSID = normalize_dtxsid(DTXSID),
      Simulation_Days = as_numeric_clean(simulation_days),
      Cmax_mgL = as_numeric_clean(cmax_overall_mgL),
      AUC_Model_Output = as_numeric_clean(auc_model_output),
      Model_Status_Raw = as.character(status),
      Status_Success = is_success_status(status)
    ) %>%
    filter(!is.na(DTXSID)) %>%
    left_join(input_lookup, by = "DTXSID") %>%
    mutate(
      Cavg_AUC_mgL = if_else(
        !is.na(AUC_Model_Output) & is.finite(AUC_Model_Output) &
          !is.na(Simulation_Days) & is.finite(Simulation_Days) &
          Simulation_Days > 0,
        AUC_Model_Output / Simulation_Days,
        NA_real_
      ),
      Complete_Kinetic_Outputs =
        Status_Success &
        !is.na(MW_g_mol) & is.finite(MW_g_mol) & MW_g_mol > 0 &
        !is.na(Cmax_mgL) & is.finite(Cmax_mgL) & Cmax_mgL > 0 &
        !is.na(Cavg_AUC_mgL) & is.finite(Cavg_AUC_mgL) & Cavg_AUC_mgL > 0
    )

  duplicate_audit <- prepared_results %>%
    count(DTXSID, name = "N_Rows") %>%
    filter(N_Rows > 1L)

  collapsed_results <- prepared_results %>%
    arrange(
      DTXSID,
      desc(Complete_Kinetic_Outputs),
      desc(Status_Success),
      SourceRow_TK
    ) %>%
    group_by(DTXSID) %>%
    slice_head(n = 1L) %>%
    ungroup() %>%
    mutate(
      Kinetic_Approach = approach_label
    )

  list(
    Results = collapsed_results,
    Duplicate_Audit = duplicate_audit
  )
}

complete_default_import <- read_pbtk_workbook(
  complete_default_tk_file,
  "Complete default kinetics"
)

partial_import <- read_pbtk_workbook(
  partial_tk_file,
  "Partly parameterized kinetics"
)

opera_import <- read_pbtk_workbook(
  opera_tk_file,
  "OPERA-informed kinetics"
)

complete_default_results <- complete_default_import$Results
partial_results <- partial_import$Results
opera_results <- opera_import$Results

# ----------------------------------------------------------------------------
# 7. COMMON COHORT SUCCESSFUL IN ALL THREE PBTK SCENARIOS
# ----------------------------------------------------------------------------

simulation_pair_audit <- complete_default_results %>%
  select(
    DTXSID,
    CompleteDefault_Status_Success = Status_Success,
    CompleteDefault_Complete = Complete_Kinetic_Outputs
  ) %>%
  full_join(
    partial_results %>%
      select(
        DTXSID,
        Partial_Status_Success = Status_Success,
        Partial_Complete = Complete_Kinetic_Outputs
      ),
    by = "DTXSID"
  ) %>%
  full_join(
    opera_results %>%
      select(
        DTXSID,
        OPERA_Status_Success = Status_Success,
        OPERA_Complete = Complete_Kinetic_Outputs
      ),
    by = "DTXSID"
  ) %>%
  mutate(
    across(
      c(
        CompleteDefault_Status_Success,
        CompleteDefault_Complete,
        Partial_Status_Success,
        Partial_Complete,
        OPERA_Status_Success,
        OPERA_Complete
      ),
      ~ replace_na(.x, FALSE)
    ),
    Complete_In_All_Three =
      CompleteDefault_Complete & Partial_Complete & OPERA_Complete,
    Pair_Status = case_when(
      Complete_In_All_Three ~ "Complete successful simulation in all three",
      TRUE ~ "Not complete in all three"
    )
  )

common_dtxsids <- simulation_pair_audit %>%
  filter(Complete_In_All_Three) %>%
  pull(DTXSID)

if (length(common_dtxsids) == 0L) {
  stop("No chemicals had complete successful simulations in all three PBTK files.")
}

common_td <- td_data %>%
  filter(DTXSID %in% common_dtxsids) %>%
  inner_join(
    stot_membership,
    by = c("ChemID", "DTXSID")
  )

if (nrow(common_td) == 0L) {
  stop("No H372, H373, or No-Class chemicals remained in the common three-model cohort.")
}

# ----------------------------------------------------------------------------
# 7B. ASSAY COVERAGE IN THE EXACT PAIRED CLASSIFICATION COHORT
# ----------------------------------------------------------------------------
# Coverage is calculated from the selected assay families in the TD workbook.
# Chemicals with zero tested assays remain in descriptive analyses, but hit
# rates and coverage-restricted discrimination are undefined for these rows.
assay_coverage <- common_td %>%
  transmute(
    ChemID, DTXSID, Group,
    N_Tested_Assays, N_Active_Assays,
    Active_Percent = if_else(
      !is.na(N_Tested_Assays) & N_Tested_Assays > 0,
      100 * N_Active_Assays / N_Tested_Assays,
      NA_real_
    ),
    Coverage_Valid = !is.na(N_Tested_Assays) &
      !is.na(N_Active_Assays) & N_Tested_Assays >= 0 &
      N_Active_Assays >= 0 & N_Active_Assays <= N_Tested_Assays
  )
if (any(!assay_coverage$Coverage_Valid)) {
  stop("Invalid/missing assay coverage counts in paired cohort; inspect TD input.")
}

assay_coverage_summary <- assay_coverage %>%
  group_by(Group) %>%
  summarise(
    N_Chemicals = n(),
    N_Zero_Tested = sum(N_Tested_Assays == 0),
    Tested_Median = median(N_Tested_Assays),
    Tested_Q25 = as.numeric(quantile(N_Tested_Assays, 0.25)),
    Tested_Q75 = as.numeric(quantile(N_Tested_Assays, 0.75)),
    Active_Median = median(N_Active_Assays),
    Hit_Rate_Median = if (all(is.na(Active_Percent))) NA_real_
      else median(Active_Percent, na.rm = TRUE),
    Hit_Rate_Q25 = if (all(is.na(Active_Percent))) NA_real_
      else as.numeric(quantile(Active_Percent, 0.25, na.rm = TRUE)),
    Hit_Rate_Q75 = if (all(is.na(Active_Percent))) NA_real_
      else as.numeric(quantile(Active_Percent, 0.75, na.rm = TRUE)),
    .groups = "drop"
  )

# Data-derived lower-quartile threshold. Computed once from the complete paired
# cohort, NOT separately by class or chosen to maximize ROC performance.
# The threshold is the 25th percentile among chemicals with >0 tested assays,
# rounded upward to an integer. If a group becomes too small, the analysis
# stops rather than silently changing the threshold.
positive_coverage <- assay_coverage$N_Tested_Assays[
  assay_coverage$N_Tested_Assays > 0
]
if (length(positive_coverage) == 0L) {
  stop("No chemicals with tested assays for coverage sensitivity analysis.")
}
coverage_cutoff <- as.integer(ceiling(
  quantile(positive_coverage, 0.25, names = FALSE)
))
coverage_cutoff_table <- tibble(
  Definition = "Ceiling of 25th percentile of number tested, among chemicals with >0 tested assays in the 759 paired cohort",
  Minimum_Tested_Assays = coverage_cutoff,
  N_Retained = sum(assay_coverage$N_Tested_Assays >= coverage_cutoff),
  N_Excluded = sum(assay_coverage$N_Tested_Assays < coverage_cutoff)
)
coverage_group_counts <- assay_coverage %>%
  mutate(Retained = N_Tested_Assays >= coverage_cutoff) %>%
  count(Group, Retained, name = "N")

coverage_kruskal <- bind_rows(
  tibble(Variable = "N_Tested_Assays",
         P_Value = kruskal.test(N_Tested_Assays ~ Group,
                               data = assay_coverage)$p.value),
  tibble(Variable = "Active_Percent",
         P_Value = kruskal.test(Active_Percent ~ Group,
                               data = assay_coverage %>%
                                 filter(!is.na(Active_Percent)))$p.value)
)

assay_coverage_plot_data <- assay_coverage %>%
  select(Group, N_Tested_Assays, Active_Percent) %>%
  pivot_longer(
    cols = c(N_Tested_Assays, Active_Percent),
    names_to = "Measure", values_to = "Value"
  ) %>%
  mutate(Measure = recode(Measure,
    N_Tested_Assays = "A. Number of tested assays",
    Active_Percent = "B. Active assays (%)"))
assay_coverage_plot <- ggplot(
  assay_coverage_plot_data, aes(x = Group, y = Value, fill = Group)
) +
  geom_violin(alpha = 0.35, width = 0.86, trim = TRUE, na.rm = TRUE) +
  geom_boxplot(width = 0.25, outlier.shape = NA, alpha = 0.80,
               na.rm = TRUE) +
  facet_wrap(~ Measure, scales = "free_y", nrow = 1) +
  scale_fill_manual(values = group_colours, guide = "none") +
  labs(title = "ToxCast assay coverage in the paired STOT-RE cohort",
       subtitle = "Selected target families; hit rate undefined for zero tested assays",
       x = "Observed STOT-RE class", y = NULL) +
  theme_classic(base_size = 11) +
  theme(strip.text = element_text(face = "bold"),
        plot.title = element_text(face = "bold", hjust = 0.5))

# ----------------------------------------------------------------------------
# 8. COHORT OVERVIEW
# ----------------------------------------------------------------------------

overview_counts <- tibble(
  Stage = factor(
    c(
      "Unique TD chemicals",
      "Successful complete-default simulations",
      "Successful partial-parameter simulations",
      "Successful OPERA-informed simulations",
      "Complete successful simulations in all three",
      "Common cohort with STOT-RE grouping"
    ),
    levels = c(
      "Unique TD chemicals",
      "Successful complete-default simulations",
      "Successful partial-parameter simulations",
      "Successful OPERA-informed simulations",
      "Complete successful simulations in all three",
      "Common cohort with STOT-RE grouping"
    )
  ),
  N = c(
    n_distinct(td_data$DTXSID),
    sum(complete_default_results$Status_Success, na.rm = TRUE),
    sum(partial_results$Status_Success, na.rm = TRUE),
    sum(opera_results$Status_Success, na.rm = TRUE),
    length(common_dtxsids),
    n_distinct(common_td$DTXSID)
  )
)

hazard_class_counts <- common_td %>%
  count(Group, name = "N") %>%
  complete(
    Group = factor(stot_group_levels, levels = stot_group_levels),
    fill = list(N = 0L)
  ) %>%
  mutate(
    Percent = 100 * N / sum(N)
  )

pair_status_counts <- simulation_pair_audit %>%
  count(Pair_Status, name = "N") %>%
  mutate(
    Percent = 100 * N / sum(N)
  )

overview_plot_a <- ggplot(
  overview_counts,
  aes(
    x = N,
    y = factor(Stage, levels = rev(levels(Stage)))
  )
) +
  geom_col(fill = "#0072B2", width = 0.68) +
  geom_text(
    aes(label = comma(N)),
    hjust = -0.15,
    size = 3.5,
    fontface = "bold"
  ) +
  scale_x_continuous(
    expand = expansion(mult = c(0, 0.35))
  ) +
  labs(
    title = "A. Cohort definition",
    x = "Number of chemicals",
    y = NULL
  ) +
  theme_classic(base_size = 10) +
  theme(
    plot.title = element_text(face = "bold", size = 11),
    axis.text.y = element_text(colour = "black")
  )

overview_plot_b <- ggplot(
  hazard_class_counts,
  aes(x = Group, y = N, fill = Group)
) +
  geom_col(width = 0.68) +
  geom_text(
    aes(
      label = paste0(
        N,
        "\n(",
        formatC(Percent, format = "f", digits = 1),
        "%)"
      )
    ),
    vjust = -0.25,
    size = 3.6,
    fontface = "bold"
  ) +
  scale_fill_manual(
    values = c(
      "H372" = "#C43C39",
      "H373" = "#E69F00",
      "No Class." = "#7A7A7A"
    ),
    guide = "none"
  ) +
  scale_y_continuous(
    expand = expansion(mult = c(0, 0.15))
  ) +
  labs(
    title = "B. STOT-RE classes",
    x = "Harmonised category",
    y = "Number of chemicals"
  ) +
  theme_classic(base_size = 10) +
  theme(
    plot.title = element_text(face = "bold", size = 11),
    axis.text = element_text(colour = "black")
  )

cohort_overview_plot <- overview_plot_a + overview_plot_b +
  plot_layout(widths = c(1.35, 1)) +
  plot_annotation(
    title = "Paired cohort: three PBTK scenarios",
    theme = theme(
      plot.title = element_text(
        face = "bold",
        size = 15,
        hjust = 0.5
      )
    )
  )

# ----------------------------------------------------------------------------
# 9. CREATE THE 18 PARAMETER SETTINGS
# ----------------------------------------------------------------------------

kinetic_long <- bind_rows(
  complete_default_results,
  partial_results,
  opera_results
) %>%
  filter(
    DTXSID %in% common_dtxsids,
    Complete_Kinetic_Outputs
  ) %>%
  select(
    DTXSID,
    Kinetic_Approach,
    MW_g_mol,
    Simulation_Days,
    Cmax_mgL,
    Cavg_AUC_mgL,
    AUC_Model_Output
  ) %>%
  pivot_longer(
    cols = c(
      Cmax_mgL,
      Cavg_AUC_mgL
    ),
    names_to = "Dose_Metric_Code",
    values_to = "Dose_Metric_mgL"
  ) %>%
  mutate(
    Dose_Metric = recode(
      Dose_Metric_Code,
      "Cmax_mgL" = "Cmax overall",
      "Cavg_AUC_mgL" = "AUC-derived average"
    ),
    Dose_Metric_uM = Dose_Metric_mgL * 1000 / MW_g_mol,
    Kinetic_Approach = factor(
      Kinetic_Approach,
      levels = kinetic_approach_levels
    ),
    Dose_Metric = factor(
      Dose_Metric,
      levels = dose_metric_levels
    )
  )

pod_long <- common_td %>%
  select(
    ChemID,
    DTXSID,
    Group,
    Group_Order,
    Median_AC50_uM,
    P05_AC50_uM,
    Minimum_AC50_uM
  ) %>%
  pivot_longer(
    cols = c(
      Median_AC50_uM,
      P05_AC50_uM,
      Minimum_AC50_uM
    ),
    names_to = "POD_Code",
    values_to = "POD_uM"
  ) %>%
  mutate(
    POD_Type = recode(
      POD_Code,
      "Median_AC50_uM" = "Median",
      "P05_AC50_uM" = "P05",
      "Minimum_AC50_uM" = "Minimum"
    ),
    POD_Type = factor(POD_Type, levels = pod_levels)
  )

analysis_data <- pod_long %>%
  inner_join(
    kinetic_long,
    by = "DTXSID"
  ) %>%
  mutate(
    OED = if_else(
      !is.na(POD_uM) & is.finite(POD_uM) & POD_uM >= 0 &
        !is.na(Dose_Metric_uM) & is.finite(Dose_Metric_uM) &
        Dose_Metric_uM > 0,
      reference_oral_dose_mgkg * POD_uM / Dose_Metric_uM,
      NA_real_
    ),
    Log10_OED = if_else(
      !is.na(OED) & is.finite(OED) & OED > 0,
      log10(OED),
      NA_real_
    ),
    Discrimination_Score = -Log10_OED,
    Kinetic_Approach_Short = recode(
      as.character(Kinetic_Approach),
      !!!kinetic_approach_short
    )
  ) %>%
  filter(
    !is.na(OED),
    is.finite(OED),
    OED > 0
  ) %>%
  distinct(
    ChemID,
    POD_Type,
    Kinetic_Approach,
    Dose_Metric,
    .keep_all = TRUE
  )

pair_check <- analysis_data %>%
  count(
    ChemID,
    POD_Type,
    Dose_Metric,
    name = "N_Approaches"
  ) %>%
  filter(N_Approaches != 3L)

if (nrow(pair_check) > 0L) {
  stop(
    "The analysis is not fully paired for ",
    nrow(pair_check),
    " chemical/POD/dose-metric combinations."
  )
}

if (n_distinct(common_td$DTXSID) != n_distinct(analysis_data$DTXSID)) {
  stop("Cohort figure and analysis data use different chemical counts.")
}
expected_n <- sum(expected_class_counts)
observed_counts <- table(factor(as.character(common_td$Group),
                                levels = names(expected_class_counts)))
if (strict_publication_cohort &&
    (!identical(as.integer(observed_counts), as.integer(expected_class_counts)) ||
     n_distinct(analysis_data$ChemID) != expected_n ||
     nrow(analysis_data) != expected_n * 18L)) {
  stop("Publication cohort mismatch: expected 137 H372, 234 H373, 388 No Class. ",
       "and 18 complete settings per chemical. Review input files.")
}
if (!strict_publication_cohort) {
  message("Non-publication mode: actual cohort = ", n_distinct(analysis_data$ChemID))
}

# ----------------------------------------------------------------------------
# 10. BINARY ROC-area ANALYSIS
# ----------------------------------------------------------------------------

binary_comparisons <- tibble::tribble(
  ~Comparison, ~Positive_Group, ~Comparison_Label,
  "H372_vs_NoClass", "H372", "H372 vs No Class.",
  "H373_vs_NoClass", "H373", "H373 vs No Class."
)

binary_data <- pmap_dfr(
  binary_comparisons,
  function(Comparison, Positive_Group, Comparison_Label) {
    analysis_data %>%
      filter(Group %in% c(Positive_Group, "No Class.")) %>%
      mutate(
        Comparison = Comparison,
        Comparison_Label = Comparison_Label,
        Binary_Group = if_else(
          as.character(Group) == Positive_Group,
          "Positive",
          "No Class."
        ),
        Binary_Group = factor(
          Binary_Group,
          levels = c("No Class.", "Positive")
        )
      )
  }
)

bootstrap_auc <- function(data, replicates = bootstrap_replicates) {
  positive <- data %>% filter(Binary_Group == "Positive")
  negative <- data %>% filter(Binary_Group == "No Class.")

  if (nrow(positive) < minimum_group_n || nrow(negative) < minimum_group_n) {
    return(rep(NA_real_, replicates))
  }

  replicate(replicates, {
    bpos <- positive[
      sample.int(nrow(positive), nrow(positive), replace = TRUE),
      , drop = FALSE
    ]
    bneg <- negative[
      sample.int(nrow(negative), nrow(negative), replace = TRUE),
      , drop = FALSE
    ]
    boot <- bind_rows(bpos, bneg)
    calculate_auc(
      boot$Discrimination_Score,
      boot$Binary_Group
    )
  })
}

analyse_binary_setting <- function(data) {
  positive_values <- data %>%
    filter(Binary_Group == "Positive") %>%
    pull(OED)

  negative_values <- data %>%
    filter(Binary_Group == "No Class.") %>%
    pull(OED)

  auc <- calculate_auc(
    data$Discrimination_Score,
    data$Binary_Group
  )

  boot <- bootstrap_auc(data)

  wilcoxon_p <- if (
    length(positive_values) >= minimum_group_n &&
    length(negative_values) >= minimum_group_n
  ) {
    tryCatch(
      suppressWarnings(
        wilcox.test(
          positive_values,
          negative_values,
          alternative = "two.sided",
          exact = FALSE
        )$p.value
      ),
      error = function(e) NA_real_
    )
  } else {
    NA_real_
  }

  gm_positive <- safe_geometric_mean(positive_values)
  gm_no_class <- safe_geometric_mean(negative_values)

  tibble(
    N_Positive = length(positive_values),
    N_NoClass = length(negative_values),
    Median_Positive = median(positive_values),
    Median_NoClass = median(negative_values),
    Geometric_Mean_Positive = gm_positive,
    Geometric_SD_Positive = safe_geometric_sd(positive_values),
    Geometric_Mean_NoClass = gm_no_class,
    Geometric_SD_NoClass = safe_geometric_sd(negative_values),
    Geometric_Mean_Fold_NoClass_over_Positive = if_else(
      !is.na(gm_positive) & gm_positive > 0 & !is.na(gm_no_class),
      gm_no_class / gm_positive,
      NA_real_
    ),
    AUC = auc,
    AUC_Lower_95 = q_or_na(boot, 0.025),
    AUC_Upper_95 = q_or_na(boot, 0.975),
    Rank_Biserial = if_else(!is.na(auc), 2 * auc - 1, NA_real_),
    Wilcoxon_P = wilcoxon_p,
    Expected_Direction = median(positive_values) < median(negative_values),
    Bootstrap_AUC = list(boot)
  )
}

set.seed(bootstrap_seed)

auc_results <- binary_data %>%
  group_by(
    Comparison,
    Comparison_Label,
    POD_Type,
    Kinetic_Approach,
    Dose_Metric
  ) %>%
  group_modify(~ analyse_binary_setting(.x)) %>%
  ungroup() %>%
  group_by(Comparison) %>%
  mutate(
    Wilcoxon_P_BH = p.adjust(Wilcoxon_P, method = "BH")
  ) %>%
  ungroup() %>%
  arrange(
    Comparison,
    POD_Type,
    Dose_Metric,
    Kinetic_Approach
  )

# ----------------------------------------------------------------------------
# 10B. STRATIFIED BOOTSTRAP 95% CI FOR GEOMETRIC-MEAN FOLD DIFFERENCES
# ----------------------------------------------------------------------------
# Resample chemicals within H372/H373 and No Class. independently, retaining
# each chemical's OED in all three PBTK scenarios (paired across scenarios).
# The bootstrap interval is percentile-based, matching the ROC CI convention.
bootstrap_fold_intervals <- function(data, reps = bootstrap_replicates) {
  wide <- data %>%
    select(ChemID, Binary_Group, Kinetic_Approach, OED) %>%
    mutate(Kinetic_Approach = as.character(Kinetic_Approach)) %>%
    pivot_wider(id_cols = c(ChemID, Binary_Group),
                names_from = Kinetic_Approach, values_from = OED)
  positives <- wide %>% filter(Binary_Group == "Positive")
  negatives <- wide %>% filter(Binary_Group == "No Class.")
  if (nrow(positives) < minimum_group_n || nrow(negatives) < minimum_group_n) {
    stop("Insufficient paired observations for fold-difference bootstrap.")
  }
  approaches <- kinetic_approach_levels
  boot_matrix <- replicate(reps, {
    pos <- positives[sample.int(nrow(positives), replace = TRUE), , drop = FALSE]
    neg <- negatives[sample.int(nrow(negatives), replace = TRUE), , drop = FALSE]
    vapply(approaches, function(a) {
      exp(mean(log(neg[[a]])) - mean(log(pos[[a]])))
    }, numeric(1))
  })
  tibble(
    Kinetic_Approach = factor(approaches, levels = kinetic_approach_levels),
    Fold_Lower_95 = apply(boot_matrix, 1, quantile, probs = 0.025),
    Fold_Upper_95 = apply(boot_matrix, 1, quantile, probs = 0.975)
  )
}

set.seed(bootstrap_seed + 600L)
fold_ci_results <- binary_data %>%
  group_by(Comparison, Comparison_Label, POD_Type, Dose_Metric) %>%
  group_modify(~ bootstrap_fold_intervals(.x)) %>%
  ungroup()

fold_ci_audit <- auc_results %>%
  select(Comparison, POD_Type, Dose_Metric, Kinetic_Approach,
         Geometric_Mean_Fold_NoClass_over_Positive) %>%
  left_join(fold_ci_results,
            by = c("Comparison", "POD_Type", "Dose_Metric", "Kinetic_Approach"))
if (any(!is.finite(fold_ci_audit$Fold_Lower_95)) ||
    any(fold_ci_audit$Fold_Lower_95 > fold_ci_audit$Fold_Upper_95)) {
  stop("Fold bootstrap confidence interval QA failed.")
}

# ----------------------------------------------------------------------------
# 11. PAIRED AUC CONTRASTS AMONG THREE PBTK PARAMETERISATIONS
# ----------------------------------------------------------------------------

contrast_definitions <- tibble::tribble(
  ~Contrast, ~Approach_A, ~Approach_B,
  "Partial_minus_Complete", "Partly parameterized kinetics", "Complete default kinetics",
  "OPERA_minus_Partial", "OPERA-informed kinetics", "Partly parameterized kinetics",
  "OPERA_minus_Complete", "OPERA-informed kinetics", "Complete default kinetics"
)

bootstrap_pairwise_delta_auc <- function(data, approach_a, approach_b,
                                         replicates = bootstrap_replicates) {
  selected <- data %>%
    filter(
      as.character(Kinetic_Approach) %in% c(approach_a, approach_b)
    ) %>%
    transmute(
      ChemID,
      Binary_Group,
      Kinetic_Approach = as.character(Kinetic_Approach),
      Discrimination_Score = as.numeric(Discrimination_Score)
    )

  duplicate_scores <- selected %>%
    count(
      ChemID,
      Binary_Group,
      Kinetic_Approach,
      name = "N_Scores"
    ) %>%
    filter(N_Scores > 1L)

  if (nrow(duplicate_scores) > 0L) {
    stop(
      "bootstrap_pairwise_delta_auc received duplicated scores. ",
      "The input must contain one score per ChemID and kinetic approach."
    )
  }

  wide <- selected %>%
    pivot_wider(
      id_cols = c(ChemID, Binary_Group),
      names_from = Kinetic_Approach,
      values_from = Discrimination_Score
    ) %>%
    filter(
      !is.na(.data[[approach_a]]),
      is.finite(.data[[approach_a]]),
      !is.na(.data[[approach_b]]),
      is.finite(.data[[approach_b]])
    )

  positive <- wide %>% filter(Binary_Group == "Positive")
  negative <- wide %>% filter(Binary_Group == "No Class.")
  if (nrow(positive) < minimum_group_n || nrow(negative) < minimum_group_n) {
    return(rep(NA_real_, replicates))
  }
  replicate(replicates, {
    boot <- bind_rows(
      positive[sample.int(nrow(positive), nrow(positive), replace = TRUE), , drop = FALSE],
      negative[sample.int(nrow(negative), nrow(negative), replace = TRUE), , drop = FALSE]
    )
    calculate_auc(boot[[approach_a]], boot$Binary_Group) -
      calculate_auc(boot[[approach_b]], boot$Binary_Group)
  })
}

set.seed(bootstrap_seed + 300L)
pairwise_delta_auc_results <- crossing(
  binary_data %>%
    distinct(Comparison, Comparison_Label, POD_Type, Dose_Metric),
  contrast_definitions
) %>%
  pmap_dfr(function(Comparison, Comparison_Label, POD_Type, Dose_Metric,
                    Contrast, Approach_A, Approach_B) {
    # IMPORTANT: use .env for the scalar values supplied by pmap().
    # Without .env, dplyr resolves Comparison, POD_Type, and Dose_Metric on
    # both sides as columns from binary_data. Each expression then compares a
    # column with itself and retains all PODs and dose metrics, creating
    # duplicate ChemID x approach rows and list-columns in pivot_wider().
    d <- binary_data %>%
      filter(
        .data$Comparison == .env$Comparison,
        as.character(.data$POD_Type) == as.character(.env$POD_Type),
        as.character(.data$Dose_Metric) == as.character(.env$Dose_Metric)
      ) %>%
      distinct(
        ChemID,
        Binary_Group,
        Kinetic_Approach,
        .keep_all = TRUE
      )

    # Fail early with an informative message if duplicate scores remain.
    duplicate_scores <- d %>%
      count(
        ChemID,
        Binary_Group,
        Kinetic_Approach,
        name = "N_Scores"
      ) %>%
      filter(N_Scores > 1L)

    if (nrow(duplicate_scores) > 0L) {
      stop(
        "Duplicate discrimination scores remain for ",
        Comparison,
        " | ",
        as.character(POD_Type),
        " | ",
        as.character(Dose_Metric),
        ". Number of duplicated chemical/approach combinations: ",
        nrow(duplicate_scores)
      )
    }

    a <- d %>%
      filter(as.character(Kinetic_Approach) == .env$Approach_A)

    b <- d %>%
      filter(as.character(Kinetic_Approach) == .env$Approach_B)
    auc_a <- calculate_auc(a$Discrimination_Score, a$Binary_Group)
    auc_b <- calculate_auc(b$Discrimination_Score, b$Binary_Group)
    boot <- bootstrap_pairwise_delta_auc(d, Approach_A, Approach_B)
    tibble(
      Comparison, Comparison_Label, POD_Type, Dose_Metric,
      Contrast, Approach_A, Approach_B,
      AUC_A = auc_a, AUC_B = auc_b,
      Delta_AUC = auc_a - auc_b,
      Delta_AUC_Lower_95 = q_or_na(boot, 0.025),
      Delta_AUC_Upper_95 = q_or_na(boot, 0.975),
      Conclusion = case_when(
        Delta_AUC_Lower_95 > 0 ~ paste0(Approach_A, " higher"),
        Delta_AUC_Upper_95 < 0 ~ paste0(Approach_B, " higher"),
        TRUE ~ "Uncertain"
      )
    )
  })

# ----------------------------------------------------------------------------
# 11B. OPERA VERSUS PARTIAL DELTA-AUC TABLE FOR LEGACY S02 FORMAT
# ----------------------------------------------------------------------------
delta_auc_results <- pairwise_delta_auc_results %>%
  filter(Contrast == "OPERA_minus_Partial") %>%
  transmute(
    Comparison, Comparison_Label, POD_Type, Dose_Metric,
    AUC_OPERA = AUC_A,
    AUC_Default = AUC_B,
    Delta_AUC_OPERA_minus_Default = Delta_AUC,
    Delta_AUC_Lower_95,
    Delta_AUC_Upper_95,
    Difference_Conclusion = case_when(
      Delta_AUC_Lower_95 > 0 ~ "OPERA higher",
      Delta_AUC_Upper_95 < 0 ~ "Partial higher",
      TRUE ~ "Uncertain"
    )
  )

# ----------------------------------------------------------------------------
# 12. JONCKHEERE-TERPSTRA ORDERED TREND
# ----------------------------------------------------------------------------

calculate_jt_pair <- function(lower_values, higher_values) {
  lower_values <- lower_values[
    !is.na(lower_values) & is.finite(lower_values)
  ]
  higher_values <- higher_values[
    !is.na(higher_values) & is.finite(higher_values)
  ]

  if (length(lower_values) == 0L || length(higher_values) == 0L) {
    return(NA_real_)
  }

  sum(
    outer(
      lower_values,
      higher_values,
      FUN = function(x, y) {
        ifelse(y > x, 1, ifelse(y == x, 0.5, 0))
      }
    )
  )
}

run_jt_setting <- function(data) {
  d <- data %>%
    mutate(Group_Order = as.integer(Group_Order)) %>%
    distinct(ChemID, .keep_all = TRUE)

  by_group <- split(d$OED, d$Group_Order)
  n_group <- table(d$Group_Order)

  if (!all(c("1", "2", "3") %in% names(by_group))) {
    return(
      tibble(
        N_Total = nrow(d),
        JT_Statistic = NA_real_,
        JT_Proportion = NA_real_,
        Kendall_Tau = NA_real_,
        P_Value = NA_real_,
        Status = "Incomplete groups"
      )
    )
  }

  jt_statistic <- sum(
    calculate_jt_pair(by_group[["1"]], by_group[["2"]]),
    calculate_jt_pair(by_group[["1"]], by_group[["3"]]),
    calculate_jt_pair(by_group[["2"]], by_group[["3"]])
  )

  jt_maximum <-
    n_group[["1"]] * n_group[["2"]] +
    n_group[["1"]] * n_group[["3"]] +
    n_group[["2"]] * n_group[["3"]]

  kendall_result <- tryCatch(
    suppressWarnings(
      cor.test(
        d$Group_Order,
        d$OED,
        method = "kendall",
        alternative = "greater",
        exact = FALSE
      )
    ),
    error = function(e) NULL
  )

  tibble(
    N_Total = nrow(d),
    JT_Statistic = jt_statistic,
    JT_Proportion = jt_statistic / jt_maximum,
    Kendall_Tau = if (
      is.null(kendall_result)
    ) NA_real_ else as.numeric(kendall_result$estimate),
    P_Value = if (
      is.null(kendall_result)
    ) NA_real_ else kendall_result$p.value,
    Status = if (
      is.null(kendall_result)
    ) "Test failed" else "Calculated"
  )
}

jt_results <- analysis_data %>%
  group_by(
    POD_Type,
    Kinetic_Approach,
    Dose_Metric
  ) %>%
  group_modify(~ run_jt_setting(.x)) %>%
  ungroup() %>%
  mutate(
    P_Adjust_BH = p.adjust(P_Value, method = "BH")
  ) %>%
  arrange(
    POD_Type,
    Dose_Metric,
    Kinetic_Approach
  )


# ----------------------------------------------------------------------------
# 13. THREE-CLASS CONFUSION MATRICES
# ----------------------------------------------------------------------------

classify_stot_oed <- function(x) {
  case_when(
    is.na(x) | !is.finite(x) | x <= 0 ~ NA_character_,
    x < 10 ~ "H372",
    x >= 10 & x <= 100 ~ "H373",
    x > 100 ~ "No Class."
  )
}

weighted_kappa <- function(tab) {
  matrix_counts <- as.matrix(tab)
  n_total <- sum(matrix_counts)

  if (n_total <= 0) return(NA_real_)

  observed <- matrix_counts / n_total
  expected <- outer(rowSums(observed), colSums(observed))
  k <- nrow(matrix_counts)
  weights <- 1 - abs(outer(seq_len(k), seq_len(k), "-")) / (k - 1)

  observed_agreement <- sum(weights * observed)
  expected_agreement <- sum(weights * expected)

  if (!is.finite(expected_agreement) || expected_agreement >= 1) {
    return(NA_real_)
  }

  (observed_agreement - expected_agreement) /
    (1 - expected_agreement)
}

calculate_confusion <- function(data) {
  d <- data %>%
    transmute(
      ChemID,
      Actual = factor(as.character(Group), levels = stot_group_levels),
      Predicted = factor(classify_stot_oed(OED), levels = stot_group_levels)
    ) %>%
    filter(!is.na(Actual), !is.na(Predicted)) %>%
    distinct(ChemID, .keep_all = TRUE) %>%
    mutate(
      Actual_Order = as.integer(Actual),
      Predicted_Order = as.integer(Predicted),
      Error_Distance = abs(Predicted_Order - Actual_Order),
      Error_Direction = case_when(
        Predicted_Order == Actual_Order ~ "Exact",
        Predicted_Order > Actual_Order ~ "Under-classification",
        TRUE ~ "Over-classification"
      )
    )

  cells <- d %>%
    count(Actual, Predicted, name = "N") %>%
    complete(
      Actual = factor(stot_group_levels, levels = stot_group_levels),
      Predicted = factor(stot_group_levels, levels = stot_group_levels),
      fill = list(N = 0L)
    ) %>%
    group_by(Actual) %>%
    mutate(
      Row_Total = sum(N),
      Row_Percent = if_else(
        Row_Total > 0,
        100 * N / Row_Total,
        NA_real_
      )
    ) %>%
    ungroup()

  wide <- cells %>%
    select(Actual, Predicted, N) %>%
    pivot_wider(
      names_from = Predicted,
      values_from = N,
      values_fill = 0
    ) %>%
    arrange(Actual)

  matrix_counts <- as.matrix(
    wide[, stot_group_levels, drop = FALSE]
  )

  sensitivities <- cells %>%
    filter(as.character(Actual) == as.character(Predicted)) %>%
    transmute(
      Class = as.character(Actual),
      Sensitivity = Row_Percent / 100
    )

  sensitivity_lookup <- setNames(
    sensitivities$Sensitivity,
    sensitivities$Class
  )

  n_total <- nrow(d)

  metrics <- tibble(
    N_Total = n_total,
    Overall_Accuracy = if_else(
      n_total > 0,
      mean(d$Error_Distance == 0),
      NA_real_
    ),
    Balanced_Accuracy = mean(
      sensitivity_lookup[stot_group_levels],
      na.rm = TRUE
    ),
    Sensitivity_H372 = unname(sensitivity_lookup["H372"]),
    Sensitivity_H373 = unname(sensitivity_lookup["H373"]),
    Sensitivity_NoClass = unname(sensitivity_lookup["No Class."]),
    Linear_Weighted_Kappa = weighted_kappa(matrix_counts),
    Exact_Percent = 100 * mean(d$Error_Distance == 0),
    One_Category_Error_Percent = 100 * mean(d$Error_Distance == 1),
    Two_Category_Error_Percent = 100 * mean(d$Error_Distance == 2),
    Underclassification_Percent =
      100 * mean(d$Error_Direction == "Under-classification"),
    Overclassification_Percent =
      100 * mean(d$Error_Direction == "Over-classification")
  )

  list(
    Data = d,
    Cells = cells,
    Metrics = metrics
  )
}

confusion_nested <- analysis_data %>%
  group_by(
    POD_Type,
    Kinetic_Approach,
    Dose_Metric
  ) %>%
  nest() %>%
  mutate(
    Result = map(data, calculate_confusion)
  )

confusion_metrics <- confusion_nested %>%
  transmute(
    POD_Type,
    Kinetic_Approach,
    Dose_Metric,
    Metrics = map(Result, "Metrics")
  ) %>%
  unnest(Metrics)

confusion_cells <- confusion_nested %>%
  transmute(
    POD_Type,
    Kinetic_Approach,
    Dose_Metric,
    Cells = map(Result, "Cells")
  ) %>%
  unnest(Cells)

confusion_classified_data <- confusion_nested %>%
  transmute(
    POD_Type,
    Kinetic_Approach,
    Dose_Metric,
    Classified_Data = map(Result, "Data")
  ) %>%
  unnest(Classified_Data)


# ----------------------------------------------------------------------------
# 13B. OVERPREDICTION OF STOT-RE AMONG ACTUAL NO-CLASS CHEMICALS
# ----------------------------------------------------------------------------
#
# Primary overprediction definition:
#   Actual category = No Class.
#   Predicted category = H372 or H373
#
# Denominator:
#   All actual No-Class chemicals within the same POD x kinetic approach x
#   dose-metric combination.
#
# Severe overprediction is reported separately:
#   Actual No Class. predicted as H372.

no_class_overprediction_data <- confusion_classified_data %>%
  filter(as.character(Actual) == "No Class.") %>%
  mutate(
    Predicted = factor(
      as.character(Predicted),
      levels = stot_group_levels
    ),
    Overpredicted_STOT_RE = as.character(Predicted) %in% c("H372", "H373"),
    Severe_Overprediction_H372 = as.character(Predicted) == "H372"
  )

overprediction_summary <- no_class_overprediction_data %>%
  group_by(
    POD_Type,
    Kinetic_Approach,
    Dose_Metric
  ) %>%
  summarise(
    N_Actual_NoClass = n_distinct(ChemID),
    N_Predicted_H372 = n_distinct(ChemID[as.character(Predicted) == "H372"]),
    N_Predicted_H373 = n_distinct(ChemID[as.character(Predicted) == "H373"]),
    N_Predicted_STOT_RE = n_distinct(ChemID[Overpredicted_STOT_RE]),
    N_Correct_NoClass = n_distinct(ChemID[as.character(Predicted) == "No Class."]),
    Overprediction_Percent = if_else(
      N_Actual_NoClass > 0,
      100 * N_Predicted_STOT_RE / N_Actual_NoClass,
      NA_real_
    ),
    Severe_Overprediction_H372_Percent = if_else(
      N_Actual_NoClass > 0,
      100 * N_Predicted_H372 / N_Actual_NoClass,
      NA_real_
    ),
    H373_Overprediction_Percent = if_else(
      N_Actual_NoClass > 0,
      100 * N_Predicted_H373 / N_Actual_NoClass,
      NA_real_
    ),
    Correct_NoClass_Percent = if_else(
      N_Actual_NoClass > 0,
      100 * N_Correct_NoClass / N_Actual_NoClass,
      NA_real_
    ),
    .groups = "drop"
  ) %>%
  mutate(
    POD_Type = factor(
      as.character(POD_Type),
      levels = pod_levels
    ),
    Kinetic_Approach = factor(
      as.character(Kinetic_Approach),
      levels = kinetic_approach_levels
    ),
    Dose_Metric = factor(
      as.character(Dose_Metric),
      levels = dose_metric_levels
    ),
    Kinetic_Approach_Short = factor(
      unname(kinetic_approach_short[as.character(Kinetic_Approach)]),
      levels = unname(kinetic_approach_short[kinetic_approach_levels])
    )
  ) %>%
  arrange(
    POD_Type,
    Dose_Metric,
    Kinetic_Approach
  )

# Audit that the No-Class denominator is constant across all 18 combinations.
overprediction_denominator_audit <- overprediction_summary %>%
  distinct(
    POD_Type,
    Dose_Metric,
    Kinetic_Approach,
    N_Actual_NoClass
  )

if (n_distinct(overprediction_summary$N_Actual_NoClass) != 1L) {
  warning(
    "The number of actual No-Class chemicals differs across parameter ",
    "combinations. Review the Overprediction_Denominator_Audit worksheet."
  )
}

# ----------------------------------------------------------------------------
# 13B. UNDERPREDICTION AMONG ACTUAL STOT-RE CHEMICALS
# ----------------------------------------------------------------------------
# Combined underprediction: actual H372 or H373 predicted as No Class.
# Denominator is all actual H372/H373 chemicals (371 in the paired cohort).
# H372 and H373 contributions are additionally exported separately.

stot_underprediction_data <- confusion_classified_data %>%
  filter(as.character(Actual) %in% c("H372", "H373")) %>%
  mutate(Underpredicted_NoClass = as.character(Predicted) == "No Class.")

underprediction_summary <- stot_underprediction_data %>%
  group_by(POD_Type, Kinetic_Approach, Dose_Metric) %>%
  summarise(
    N_Actual_STOT_RE = n_distinct(ChemID),
    N_Actual_H372 = n_distinct(ChemID[as.character(Actual) == "H372"]),
    N_Actual_H373 = n_distinct(ChemID[as.character(Actual) == "H373"]),
    N_Underpredicted = n_distinct(ChemID[Underpredicted_NoClass]),
    N_H372_to_NoClass = n_distinct(ChemID[
      as.character(Actual) == "H372" & Underpredicted_NoClass]),
    N_H373_to_NoClass = n_distinct(ChemID[
      as.character(Actual) == "H373" & Underpredicted_NoClass]),
    Underprediction_Percent = 100 * N_Underpredicted / N_Actual_STOT_RE,
    H372_to_NoClass_Percent = 100 * N_H372_to_NoClass / N_Actual_H372,
    H373_to_NoClass_Percent = 100 * N_H373_to_NoClass / N_Actual_H373,
    .groups = "drop"
  ) %>%
  mutate(
    POD_Type = factor(as.character(POD_Type), levels = pod_levels),
    Kinetic_Approach = factor(as.character(Kinetic_Approach),
                              levels = kinetic_approach_levels),
    Dose_Metric = factor(as.character(Dose_Metric),
                         levels = dose_metric_levels)
  ) %>%
  arrange(POD_Type, Dose_Metric, Kinetic_Approach)

if (nrow(underprediction_summary) != 18L ||
    (strict_publication_cohort && (
      any(underprediction_summary$N_Actual_STOT_RE != 371L) ||
      any(underprediction_summary$N_Actual_H372 != 137L) ||
      any(underprediction_summary$N_Actual_H373 != 234L))) ||
    any(underprediction_summary$N_Underpredicted !=
          underprediction_summary$N_H372_to_NoClass +
          underprediction_summary$N_H373_to_NoClass)) {
  stop("Underprediction cohort or numerator validation failed.")
}

# ----------------------------------------------------------------------------
# 13B. ASSAY COVERAGE SENSITIVITY AND CORRELATIONS
# ----------------------------------------------------------------------------
# 9B. ASSAY COVERAGE AND SPEARMAN CORRELATIONS (PAIRED COHORT ONLY)
# ----------------------------------------------------------------------------
# Assay counts refer to the preselected ToxCast target families in the TD input.
# One row per chemical is used. The same 759-chemical cohort underlying the
# three PBTK comparisons is used throughout; no broader ToxCast set is added.
#
# Primary descriptive question: Are the number of tested assays and the
# percentage of active assays associated with IVIVE-derived OEDs?
# Analyses are pooled and separately within H372, H373, and No Class.
# Spearman rho is invariant to log10 transformation of positive OEDs.

assay_coverage_cohort <- common_td %>%
  transmute(
    ChemID, DTXSID, Group,
    N_Tested_Assays,
    N_Active_Assays,
    Active_Percent = if_else(
      is.finite(N_Tested_Assays) & N_Tested_Assays > 0,
      100 * N_Active_Assays / N_Tested_Assays,
      NA_real_
    )
  )

if (anyDuplicated(assay_coverage_cohort$ChemID) > 0L) {
  stop("Assay coverage has duplicated ChemIDs in the paired cohort.")
}

if (any(
  !is.finite(assay_coverage_cohort$N_Tested_Assays) |
    !is.finite(assay_coverage_cohort$N_Active_Assays) |
    assay_coverage_cohort$N_Tested_Assays < 0 |
    assay_coverage_cohort$N_Active_Assays < 0 |
    assay_coverage_cohort$N_Active_Assays > assay_coverage_cohort$N_Tested_Assays
)) {
  stop("Invalid assay counts in the final paired cohort. Check TD input.")
}

# Merge once by ChemID, without changing the OED analysis itself.
coverage_oed_data <- analysis_data %>%
  left_join(
    assay_coverage_cohort %>%
      select(ChemID, N_Tested_Assays, N_Active_Assays, Active_Percent),
    by = "ChemID"
  )

if (n_distinct(coverage_oed_data$ChemID) != n_distinct(common_td$ChemID) ||
    nrow(coverage_oed_data) != nrow(analysis_data)) {
  stop("Assay-coverage join changed the paired chemical cohort or row count.")
}

# Use complete cases per predictor, so zero-tested substances contribute to
# the tested-assay-count correlation but not to the percentage-active analysis.
# A constant predictor returns NA instead of an undefined test statistic.
run_coverage_spearman <- function(data, predictor) {
  x <- as.numeric(data[[predictor]])
  y <- as.numeric(data$Log10_OED)
  valid <- is.finite(x) & is.finite(y)
  x <- x[valid]
  y <- y[valid]

  if (length(x) < 3L || n_distinct(x) < 2L || n_distinct(y) < 2L) {
    return(tibble(
      N_Chemicals = length(x),
      Spearman_Rho = NA_real_,
      P_Value = NA_real_,
      Status = "Insufficient data or constant values"
    ))
  }

  result <- tryCatch(
    suppressWarnings(
      cor.test(x, y, method = "spearman", exact = FALSE)
    ),
    error = function(e) NULL
  )

  tibble(
    N_Chemicals = length(x),
    Spearman_Rho = if (is.null(result)) NA_real_
      else as.numeric(result$estimate),
    P_Value = if (is.null(result)) NA_real_ else result$p.value,
    Status = if (is.null(result)) "Test failed" else "Calculated"
  )
}

coverage_spearman_input <- bind_rows(
  coverage_oed_data %>% mutate(Correlation_Group = "All classes"),
  coverage_oed_data %>%
    mutate(Correlation_Group = as.character(Group))
) %>%
  mutate(
    Correlation_Group = factor(
      Correlation_Group,
      levels = c("All classes", stot_group_levels)
    )
  )

coverage_spearman_results <- coverage_spearman_input %>%
  group_by(POD_Type, Kinetic_Approach, Dose_Metric, Correlation_Group) %>%
  group_modify(~ bind_rows(lapply(
    c("N_Tested_Assays", "Active_Percent"),
    function(predictor) {
      run_coverage_spearman(.x, predictor) %>%
        mutate(Predictor = predictor, .before = 1)
    }
  ))) %>%
  ungroup() %>%
  mutate(
    Predictor = recode(
      Predictor,
      N_Tested_Assays = "Number of tested assays",
      Active_Percent = "Percentage of active assays"
    ),
    # Adjustment is exploratory, across all reported correlations.
    P_Adjust_BH = p.adjust(P_Value, method = "BH")
  ) %>%
  select(POD_Type, Kinetic_Approach, Dose_Metric,
         Correlation_Group, Predictor, N_Chemicals,
         Spearman_Rho, P_Value, P_Adjust_BH, Status) %>%
  arrange(POD_Type, Dose_Metric, Kinetic_Approach,
          Correlation_Group, Predictor)

# A concise publication-oriented worksheet for P05/OPERA/Cmax, including
# pooled and within-class correlations. The full results remain available.
coverage_spearman_primary <- coverage_spearman_results %>%
  filter(
    as.character(POD_Type) == "P05",
    as.character(Kinetic_Approach) == "OPERA-informed kinetics",
    as.character(Dose_Metric) == "Cmax overall"
  )

if (nrow(coverage_spearman_primary) != 8L) {
  stop("Expected eight P05/OPERA/Cmax correlations (2 predictors x 4 groups).")
}

# ----------------------------------------------------------------------------
coverage_restricted_roc <- binary_data %>%
  inner_join(assay_coverage %>% select(ChemID, N_Tested_Assays),
             by = "ChemID") %>%
  filter(N_Tested_Assays >= coverage_cutoff) %>%
  group_by(Comparison, Comparison_Label, POD_Type,
           Kinetic_Approach, Dose_Metric) %>%
  summarise(
    N_Positive = sum(Binary_Group == "Positive"),
    N_NoClass = sum(Binary_Group == "No Class."),
    ROC_Area = if (N_Positive >= minimum_group_n &&
                   N_NoClass >= minimum_group_n)
      calculate_auc(Discrimination_Score, Binary_Group) else NA_real_,
    .groups = "drop"
  )

# ----------------------------------------------------------------------------
# 13C. OED CENTERING SENSITIVITY: LOCATION VS CHEMICAL-SPECIFIC PATTERN
# ----------------------------------------------------------------------------
# For each POD and dose metric, all scenarios are normalized to the same
# geometric mean across the SAME paired cohort. The common target is the
# geometric mean of the pooled log-OEDs, not a class-specific reference.
# Centering preserves within-scenario rank, ROC area, JT ordering, and
# geometric-mean between-class fold ratios; it changes fixed-threshold mapping.
# Pooled target is the geometric mean of all three model OED distributions
# within each POD and dose metric, using exactly the same chemicals.
centered_oed_data <- analysis_data %>%
  group_by(POD_Type, Dose_Metric) %>%
  mutate(Common_Log10_Mean = mean(log10(OED))) %>%
  group_by(POD_Type, Dose_Metric, Kinetic_Approach) %>%
  mutate(
    Scenario_Log10_Mean = mean(log10(OED)),
    Centering_Factor = 10^(Common_Log10_Mean - Scenario_Log10_Mean),
    OED_Original = OED,
    OED_Centered = OED_Original * Centering_Factor
  ) %>%
  ungroup()

# QA: centering must not change ranks or geometric-mean fold separation.
centering_qa <- centered_oed_data %>%
  group_by(POD_Type, Dose_Metric, Kinetic_Approach) %>%
  summarise(
    Original_Log10_Mean = mean(log10(OED_Original)),
    Centered_Log10_Mean = mean(log10(OED_Centered)),
    Rank_Unchanged = isTRUE(all.equal(rank(OED_Original),
                                      rank(OED_Centered))),
    .groups = "drop"
  )
if (any(!centering_qa$Rank_Unchanged) ||
    any(!is.finite(centered_oed_data$OED_Centered))) {
  stop("Centering QA failed: invalid centered values or changed ranks.")
}
centered_long <- bind_rows(
  centered_oed_data %>%
    mutate(Centering = "Original"),
  centered_oed_data %>%
    mutate(Centering = "Centered", OED = OED_Centered)
) %>%
  mutate(Centering = factor(Centering, levels = c("Original", "Centered")))

centered_confusion_nested <- centered_long %>%
  group_by(POD_Type, Dose_Metric, Kinetic_Approach, Centering) %>%
  nest() %>%
  mutate(Result = map(data, calculate_confusion))
centered_confusion_metrics <- centered_confusion_nested %>%
  transmute(POD_Type, Dose_Metric, Kinetic_Approach, Centering,
            Metrics = map(Result, "Metrics")) %>%
  unnest(Metrics)
centered_confusion_cells <- centered_confusion_nested %>%
  transmute(POD_Type, Dose_Metric, Kinetic_Approach, Centering,
            Cells = map(Result, "Cells")) %>%
  unnest(Cells)
centered_overprediction <- centered_confusion_cells %>%
  filter(as.character(Actual) == "No Class.") %>%
  group_by(POD_Type, Dose_Metric, Kinetic_Approach, Centering) %>%
  summarise(
    N_NoClass = sum(N),
    N_Overpredicted = sum(N[as.character(Predicted) != "No Class."]),
    N_Severe = sum(N[as.character(Predicted) == "H372"]),
    Overprediction_Percent = 100 * N_Overpredicted / N_NoClass,
    Severe_Percent = 100 * N_Severe / N_NoClass,
    .groups = "drop"
  )
centered_impact <- centered_overprediction %>%
  select(POD_Type, Dose_Metric, Kinetic_Approach, Centering,
         Overprediction_Percent) %>%
  pivot_wider(names_from = Centering, values_from = Overprediction_Percent) %>%
  mutate(Change_After_Centering_pp = Centered - Original)

# Chemical-specific log10 OED changes, including all three paired contrasts.
paired_oed_log_shift <- centered_oed_data %>%
  select(ChemID, DTXSID, Group, POD_Type, Dose_Metric,
         Kinetic_Approach, OED_Original) %>%
  mutate(Kinetic_Approach = as.character(Kinetic_Approach)) %>%
  pivot_wider(
    id_cols = c(ChemID, DTXSID, Group, POD_Type, Dose_Metric),
    names_from = Kinetic_Approach,
    values_from = OED_Original
  ) %>%
  mutate(
    Log10_OPERA_vs_Complete = log10(`OPERA-informed kinetics`) -
      log10(`Complete default kinetics`),
    Log10_OPERA_vs_Partial = log10(`OPERA-informed kinetics`) -
      log10(`Partly parameterized kinetics`),
    Log10_Partial_vs_Complete = log10(`Partly parameterized kinetics`) -
      log10(`Complete default kinetics`)
  )
paired_oed_log_shift_summary <- paired_oed_log_shift %>%
  pivot_longer(
    cols = starts_with("Log10_"),
    names_to = "Contrast", values_to = "Log10_Change"
  ) %>%
  group_by(POD_Type, Dose_Metric, Group, Contrast) %>%
  summarise(
    N = n(),
    Median_Log10_Change = median(Log10_Change),
    IQR_Log10_Change = IQR(Log10_Change),
    .groups = "drop"
  )

# 14. CHEMICAL-LEVEL OED TABLE ACROSS THREE PBTK SCENARIOS
# ----------------------------------------------------------------------------
paired_oed_data <- analysis_data %>%
  select(ChemID, DTXSID, Group, POD_Type, Dose_Metric, Kinetic_Approach, OED) %>%
  mutate(Kinetic_Approach = as.character(Kinetic_Approach)) %>%
  pivot_wider(names_from = Kinetic_Approach, values_from = OED)

paired_oed_summary <- analysis_data %>%
  group_by(POD_Type, Dose_Metric, Group, Kinetic_Approach) %>%
  summarise(
    N = n_distinct(ChemID),
    Median_OED = median(OED),
    Geometric_Mean_OED = safe_geometric_mean(OED),
    Geometric_SD_OED = safe_geometric_sd(OED),
    .groups = "drop"
  )

# ----------------------------------------------------------------------------
# 14B. CHEMICAL-SPECIFIC OED SHIFTS: OPERA VERSUS COMPLETE DEFAULTS
# ----------------------------------------------------------------------------
# One row per chemical/POD/dose metric; the three scenarios are fully paired.
# Median and IQR are calculated from individual log10 OED ratios, not from
# ratios of group-level medians. Positive values indicate higher OPERA OEDs.
# The summary includes all PODs for auditing; the figure displays P05 only.

oed_shift_chemical_data <- paired_oed_data %>%
  mutate(
    Log10_OPERA_vs_Complete = log10(`OPERA-informed kinetics`) -
      log10(`Complete default kinetics`)
  )

if (any(!is.finite(oed_shift_chemical_data$Log10_OPERA_vs_Complete))) {
  stop("Non-finite chemical-specific OED shifts detected.")
}

oed_shift_summary <- oed_shift_chemical_data %>%
  group_by(POD_Type, Dose_Metric, Group) %>%
  summarise(
    N = n_distinct(ChemID),
    Median_Log10_Change = median(Log10_OPERA_vs_Complete),
    Q25_Log10_Change = as.numeric(quantile(Log10_OPERA_vs_Complete, 0.25)),
    Q75_Log10_Change = as.numeric(quantile(Log10_OPERA_vs_Complete, 0.75)),
    IQR_Log10_Change = IQR(Log10_OPERA_vs_Complete),
    .groups = "drop"
  )

# QA: all three class panels must contain the same paired chemicals under both
# dose metrics. A group-specific median must lie inside its interquartile range.
shift_qa <- oed_shift_summary %>%
  filter(
    !is.finite(Median_Log10_Change) |
      Q25_Log10_Change > Median_Log10_Change |
      Q75_Log10_Change < Median_Log10_Change |
      N < minimum_group_n
  )
if (nrow(shift_qa) > 0L) {
  stop("OED-shift median/IQR validation failed; inspect shift_qa.")
}

p05_oed_shift_plot_data <- oed_shift_summary %>%
  filter(as.character(POD_Type) == "P05") %>%
  mutate(
    Group = factor(as.character(Group), levels = rev(stot_group_levels)),
    Dose_Metric = factor(as.character(Dose_Metric), levels = dose_metric_levels)
  )

if (nrow(p05_oed_shift_plot_data) != 6L) {
  stop("Expected exactly six P05 class-by-dose-metric shift summaries.")
}

# Common, symmetric x-axis for both panels, including the full IQRs.
shift_axis_max <- max(abs(c(
  p05_oed_shift_plot_data$Q25_Log10_Change,
  p05_oed_shift_plot_data$Q75_Log10_Change,
  0
)))
shift_axis_limit <- max(0.1, ceiling(shift_axis_max / 0.1) * 0.1)

p05_oed_shift_plot <- ggplot(
  p05_oed_shift_plot_data,
  aes(x = Median_Log10_Change, y = Group, colour = Group)
) +
  geom_vline(xintercept = 0, colour = "grey45", linewidth = 0.6,
             linetype = "dashed") +
  geom_segment(
    aes(x = Q25_Log10_Change, xend = Q75_Log10_Change,
        y = Group, yend = Group),
    linewidth = 0.8
  ) +
  geom_point(size = 3.5) +
  facet_wrap(~ Dose_Metric, nrow = 1, scales = "fixed") +
  scale_colour_manual(values = group_colours, guide = "none") +
  scale_x_continuous(
    limits = c(-shift_axis_limit, shift_axis_limit),
    breaks = seq(-shift_axis_limit, shift_axis_limit, by = 0.2),
    labels = label_number(accuracy = 0.1, style_positive = "plus")
  ) +
  labs(
    title = "Class-specific OED changes after full PBTK parameterisation",
    subtitle = "P05; OPERA-informed minus complete-default kinetics",
    x = expression(Delta * log[10] * "(OED)"),
    y = "Observed STOT-RE class",
    caption = paste0(
      "Points indicate median paired chemical-specific log10 OED changes; ",
      "horizontal bars indicate the interquartile range (25th–75th percentile). ",
      "Positive values indicate higher OEDs under OPERA-informed kinetics."
    )
  ) +
  theme_classic(base_size = 11) +
  theme(
    strip.background = element_rect(fill = "grey94", colour = "grey55"),
    strip.text = element_text(face = "bold"),
    axis.text = element_text(colour = "black"),
    axis.text.y = element_text(face = "bold"),
    panel.border = element_rect(fill = NA, colour = "grey55"),
    plot.title = element_text(face = "bold", size = 14, hjust = 0.5),
    plot.subtitle = element_text(hjust = 0.5),
    plot.caption = element_text(size = 8, colour = "grey30", hjust = 0)
  )

# ----------------------------------------------------------------------------
# 15. PERFORMANCE SUMMARY TABLE
# ----------------------------------------------------------------------------

performance_summary <- auc_results %>%
  select(
    Comparison,
    POD_Type,
    Kinetic_Approach,
    Dose_Metric,
    AUC
  ) %>%
  pivot_wider(
    names_from = Comparison,
    values_from = AUC
  ) %>%
  left_join(
    jt_results %>%
      select(
        POD_Type,
        Kinetic_Approach,
        Dose_Metric,
        Kendall_Tau,
        JT_Proportion,
        P_Adjust_BH
      ),
    by = c(
      "POD_Type",
      "Kinetic_Approach",
      "Dose_Metric"
    )
  ) %>%
  left_join(
    confusion_metrics %>%
      select(
        POD_Type,
        Kinetic_Approach,
        Dose_Metric,
        Balanced_Accuracy,
        Linear_Weighted_Kappa,
        Sensitivity_H372,
        Sensitivity_H373,
        Sensitivity_NoClass,
        Underclassification_Percent,
        Overclassification_Percent
      ),
    by = c(
      "POD_Type",
      "Kinetic_Approach",
      "Dose_Metric"
    )
  ) %>%
  mutate(
    Minimum_AUC = pmin(
      H372_vs_NoClass,
      H373_vs_NoClass,
      na.rm = FALSE
    )
  )

# ----------------------------------------------------------------------------
# 16. COMMON FIGURE STYLES
# ----------------------------------------------------------------------------

# Shared figure styles are defined in Section 1 before first use.

# ----------------------------------------------------------------------------
# 17. FIGURE 2: ROC-area FOREST
# ----------------------------------------------------------------------------

auc_plot_data <- auc_results %>%
  mutate(
    Comparison_Label = factor(
      Comparison_Label,
      levels = comparison_levels
    ),
    POD_Type = factor(
      as.character(POD_Type),
      levels = rev(pod_levels)
    ),
    Kinetic_Approach = factor(
      Kinetic_Approach,
      levels = kinetic_approach_plot_levels
    ),
    Dose_Metric = factor(
      Dose_Metric,
      levels = dose_metric_levels
    ),
    Plot_Group = interaction(
      Kinetic_Approach,
      Dose_Metric,
      drop = TRUE
    )
  )

auc_axis_values <- c(
  auc_plot_data$AUC,
  auc_plot_data$AUC_Lower_95,
  auc_plot_data$AUC_Upper_95,
  0.5,
  0.7
)

auc_axis_values <- auc_axis_values[
  !is.na(auc_axis_values) & is.finite(auc_axis_values)
]

auc_axis_lower <- max(
  0,
  floor(min(auc_axis_values) / 0.05) * 0.05
)

auc_axis_upper <- min(
  1,
  ceiling(max(auc_axis_values) / 0.05) * 0.05
)

auc_axis_breaks <- seq(
  auc_axis_lower,
  auc_axis_upper,
  by = 0.05
)

auc_forest_plot <- ggplot(
  auc_plot_data,
  aes(
    x = AUC,
    y = POD_Type,
    colour = Kinetic_Approach,
    fill = Kinetic_Approach,
    shape = Dose_Metric,
    group = Plot_Group
  )
) +
  geom_vline(
    xintercept = 0.5,
    colour = "grey35",
    linewidth = 0.55
  ) +
  geom_vline(
    xintercept = 0.7,
    colour = "grey55",
    linewidth = 0.50,
    linetype = "dashed"
  ) +
  geom_errorbar(
    aes(
      xmin = AUC_Lower_95,
      xmax = AUC_Upper_95
    ),
    position = position_dodge(width = 0.62),
    width = 0.12,
    linewidth = 0.62
  ) +
  geom_point(
    position = position_dodge(width = 0.62),
    size = 3.2,
    stroke = 0.85
  ) +
  facet_wrap(
    ~ Comparison_Label,
    nrow = 1,
    scales = "fixed"
  ) +
  scale_colour_manual(
    values = approach_colours,
    labels = kinetic_approach_short,
    name = "Kinetic approach"
  ) +
  scale_fill_manual(
    values = approach_colours,
    guide = "none"
  ) +
  scale_shape_manual(
    values = metric_shapes,
    name = "Dose metric"
  ) +
  scale_x_continuous(
    limits = c(auc_axis_lower, auc_axis_upper),
    breaks = auc_axis_breaks,
    labels = label_number(accuracy = 0.05),
    expand = expansion(mult = c(0.01, 0.02))
  ) +
  labs(
    title = "STOT-RE discrimination across three PBTK parameterisations",
    subtitle = paste0(
      "ROC area based on -log10(OED); horizontal bars show ",
      bootstrap_replicates,
      "-replicate bootstrap 95% confidence intervals"
    ),
    x = "Area under the ROC curve",
    y = "Bioactivity point of departure",
    caption = paste0(
      "Solid vertical line: chance-level ROC area (0.50); ",
      "dashed line: ROC-area reference at 0.70."
    )
  ) +
  theme_classic(base_size = 11) +
  theme(
    strip.background = element_rect(fill = "grey94", colour = "grey45"),
    strip.text = element_text(face = "bold"),
    axis.text = element_text(colour = "black"),
    axis.text.y = element_text(face = "bold"),
    panel.border = element_rect(fill = NA, colour = "grey55"),
    legend.position = "top",
    plot.title = element_text(face = "bold", size = 15, hjust = 0.5),
    plot.subtitle = element_text(hjust = 0.5),
    plot.caption = element_text(size = 8, colour = "grey30", hjust = 0)
  )

# ----------------------------------------------------------------------------
# 19. FIGURE 4: GEOMETRIC-MEAN FOLD DIFFERENCE
# ----------------------------------------------------------------------------

fold_plot_data <- auc_results %>%
  left_join(fold_ci_results,
            by = c("Comparison", "Comparison_Label", "POD_Type", "Dose_Metric",
                   "Kinetic_Approach")) %>%
  mutate(
    Comparison_Label = factor(
      Comparison_Label,
      levels = comparison_levels
    ),
    POD_Type = factor(
      as.character(POD_Type),
      levels = rev(pod_levels)
    ),
    Kinetic_Approach = factor(
      Kinetic_Approach,
      levels = kinetic_approach_plot_levels
    ),
    Dose_Metric = factor(
      Dose_Metric,
      levels = dose_metric_levels
    ),
    Plot_Group = interaction(
      Kinetic_Approach,
      Dose_Metric,
      drop = TRUE
    )
  )

fold_values <- c(fold_plot_data$Geometric_Mean_Fold_NoClass_over_Positive, fold_plot_data$Fold_Lower_95, fold_plot_data$Fold_Upper_95)
fold_values <- fold_values[
  !is.na(fold_values) & is.finite(fold_values) & fold_values > 0
]

# Protect against an empty set of valid fold differences.
if (length(fold_values) == 0L) fold_values <- 1

# Linear 0-15 fold display, with ticks at 0, 2, ..., 14.
# Bootstrap values beyond 15 remain in Excel and are visually clipped only.
fold_limits <- c(0, 15)
fold_breaks <- seq(0, 14, by = 2)

fold_difference_plot <- ggplot(
  fold_plot_data,
  aes(
    x = Geometric_Mean_Fold_NoClass_over_Positive,
    y = POD_Type,
    colour = Kinetic_Approach,
    fill = Kinetic_Approach,
    shape = Dose_Metric,
    group = Plot_Group
  )
) +
  geom_vline(
    xintercept = 1,
    colour = "grey35",
    linewidth = 0.60,
    linetype = "solid"
  ) +
  geom_vline(
    xintercept = 10,
    colour = "#8B1A1A",
    linewidth = 0.65,
    linetype = "dashed"
  ) +

  geom_point(
    position = position_dodge(width = 0.62),
    size = 3.2,
    stroke = 0.85
  ) +
  facet_wrap(
    ~ Comparison_Label,
    nrow = 1,
    scales = "fixed"
  ) +
  scale_x_continuous(
    breaks = fold_breaks,
    labels = scales::label_number(accuracy = 1),
    expand = expansion(mult = c(0.01, 0.01))
  ) +
  coord_cartesian(xlim = fold_limits) +
  scale_colour_manual(
    values = approach_colours,
    labels = kinetic_approach_short,
    name = "Kinetic approach"
  ) +
  scale_fill_manual(
    values = approach_colours,
    guide = "none"
  ) +
  scale_shape_manual(
    values = metric_shapes,
    name = "Dose metric"
  ) +
  labs(
    title = "Magnitude of STOT-RE OED separation",
    subtitle = paste0(
      "Geometric-mean fold differences; linear x-axis (0-15). "
    ),
    x = "OED fold difference (No Class. / classified)",
    y = "Bioactivity point of departure",
    caption = paste0(
      "Solid line: 1-fold (no difference); dashed dark-red line: ",
      "10-fold visual reference."
    )
  ) +
  theme_classic(base_size = 11) +
  theme(
    strip.background = element_rect(fill = "grey94", colour = "grey45"),
    strip.text = element_text(face = "bold"),
    axis.text = element_text(colour = "black"),
    axis.text.y = element_text(face = "bold"),
    panel.border = element_rect(fill = NA, colour = "grey55"),
    legend.position = "top",
    plot.title = element_text(face = "bold", size = 15, hjust = 0.5),
    plot.subtitle = element_text(hjust = 0.5),
    plot.caption = element_text(size = 8, colour = "grey30", hjust = 0)
  )

# ----------------------------------------------------------------------------
# 21. FIGURE 6: P05 OED VIOLIN/BOXPLOTS IN 2 x 3 LAYOUT
# ----------------------------------------------------------------------------

p05_distribution_data <- analysis_data %>%
  filter(POD_Type == "P05") %>%
  mutate(
    Dose_Metric = factor(
      Dose_Metric,
      levels = dose_metric_levels,
      labels = c(
        "Cmax overall",
        "AUC-derived average"
      )
    ),
    Kinetic_Approach_Short = factor(
      Kinetic_Approach_Short,
      levels = c(
        "Complete defaults",
        "Partial parameters",
        "OPERA-informed"
      )
    ),
    Group = factor(Group, levels = stot_group_levels)
  )

if (nrow(p05_distribution_data) == 0L ||
    !any(is.finite(p05_distribution_data$OED) & p05_distribution_data$OED > 0)) {
  stop("No finite positive P05 OED values are available for the P05 figures.")
}
p05_y_lower_exp <- floor(log10(min(p05_distribution_data$OED, na.rm = TRUE)))
p05_y_upper_exp <- ceiling(log10(max(p05_distribution_data$OED, na.rm = TRUE)))
if (p05_y_lower_exp == p05_y_upper_exp) {
  p05_y_lower_exp <- p05_y_lower_exp - 1L
  p05_y_upper_exp <- p05_y_upper_exp + 1L
}
p05_y_limits <- 10 ^ c(p05_y_lower_exp, p05_y_upper_exp)
p05_y_breaks <- 10 ^ seq(
  p05_y_lower_exp,
  p05_y_upper_exp,
  by = 1
)

p05_distribution_summary <- p05_distribution_data %>%
  group_by(
    Kinetic_Approach_Short,
    Dose_Metric,
    Group
  ) %>%
  summarise(
    N = n_distinct(ChemID),
    Median = median(OED),
    .groups = "drop"
  )

p05_distribution_plot <- ggplot(
  p05_distribution_data,
  aes(x = Group, y = OED)
) +
  geom_hline(
    yintercept = 10,
    linetype = "dashed",
    colour = "#D55E00",
    linewidth = 0.55
  ) +
  geom_hline(
    yintercept = 100,
    linetype = "dashed",
    colour = "#0072B2",
    linewidth = 0.55
  ) +
  geom_violin(
    aes(fill = Group),
    width = 0.88,
    scale = "width",
    trim = TRUE,
    alpha = 0.45,
    colour = NA
  ) +
  geom_jitter(
    width = 0.10,
    size = 0.65,
    alpha = 0.20,
    colour = "black"
  ) +
  geom_boxplot(
    aes(fill = Group),
    width = 0.28,
    outlier.shape = NA,
    alpha = 0.85,
    linewidth = 0.30
  ) +
  geom_point(
    data = p05_distribution_summary,
    aes(x = Group, y = Median),
    inherit.aes = FALSE,
    shape = 21,
    size = 2.3,
    stroke = 0.50,
    fill = "white",
    colour = "black"
  ) +
  facet_grid(
    rows = vars(Dose_Metric),
    cols = vars(Kinetic_Approach_Short),
    scales = "fixed",
    switch = "y"
  ) +
  scale_fill_manual(
    values = group_colours,
    guide = "none"
  ) +
  scale_y_log10(
    limits = p05_y_limits,
    breaks = p05_y_breaks,
    labels = power_of_ten_labels,
    expand = expansion(mult = c(0.02, 0.04))
  ) +
  scale_x_discrete(drop = FALSE) +
  labs(
    title = "P05-based STOT-RE OED distributions",
    subtitle = paste0(
      "Columns compare the three PBTK parameterisations; rows compare Cmax and ",
      "AUC-derived average concentration"
    ),
    x = "Harmonised hazard category",
    y = "Oral equivalent dose (mg/kg bw/day)",
    caption = paste0(
      "Dashed lines indicate 10 and 100 mg/kg bw/day. ",
      "All six panels use identical power-of-ten scaling."
    )
  ) +
  theme_classic(base_size = 10) +
  theme(
    strip.background = element_rect(fill = "grey94", colour = "grey55"),
    strip.text = element_text(face = "bold", size = 10),
    axis.text = element_text(colour = "black"),
    axis.text.x = element_text(size = 8.5),
    panel.border = element_rect(fill = NA, colour = "grey55"),
    plot.title = element_text(face = "bold", size = 15, hjust = 0.5),
    plot.subtitle = element_text(hjust = 0.5),
    plot.caption = element_text(size = 8, colour = "grey30", hjust = 0)
  )

# ----------------------------------------------------------------------------
# 22. FIGURE 7: P05 CONFUSION MATRICES IN MATCHING 2 x 3 LAYOUT
# ----------------------------------------------------------------------------

p05_confusion_cells <- confusion_cells %>%
  filter(POD_Type == "P05") %>%
  mutate(
    Dose_Metric = factor(
      Dose_Metric,
      levels = dose_metric_levels,
      labels = c(
        "Cmax overall",
        "AUC-derived average"
      )
    ),
    Kinetic_Approach_Short = recode(
      as.character(Kinetic_Approach),
      !!!kinetic_approach_short
    ),
    Kinetic_Approach_Short = factor(
      Kinetic_Approach_Short,
      levels = c(
        "Complete defaults",
        "Partial parameters",
        "OPERA-informed"
      )
    ),
    Label = paste0(
      formatC(Row_Percent, format = "f", digits = 1),
      "%\n(n = ",
      N,
      ")"
    ),
    Diagonal = as.character(Actual) == as.character(Predicted)
  )

p05_confusion_metrics <- confusion_metrics %>%
  filter(POD_Type == "P05") %>%
  mutate(
    Dose_Metric = factor(
      Dose_Metric,
      levels = dose_metric_levels,
      labels = c(
        "Cmax overall",
        "AUC-derived average"
      )
    ),
    Kinetic_Approach_Short = recode(
      as.character(Kinetic_Approach),
      !!!kinetic_approach_short
    ),
    Kinetic_Approach_Short = factor(
      Kinetic_Approach_Short,
      levels = c(
        "Complete defaults",
        "Partial parameters",
        "OPERA-informed"
      )
    ),
    Metric_Label = paste0(
      "Balanced accuracy = ",
      formatC(Balanced_Accuracy, format = "f", digits = 3),
      "\nWeighted kappa = ",
      formatC(Linear_Weighted_Kappa, format = "f", digits = 3)
    )
  )

p05_confusion_plot <- ggplot(
  p05_confusion_cells,
  aes(x = Predicted, y = Actual, fill = Row_Percent)
) +
  geom_tile(
    colour = "white",
    linewidth = 1.10
  ) +
  geom_tile(
    data = p05_confusion_cells %>% filter(Diagonal),
    fill = NA,
    colour = "black",
    linewidth = 0.95
  ) +
  geom_text(
    aes(label = Label),
    size = 3.6,
    fontface = "bold",
    lineheight = 0.95
  ) +
  geom_text(
    data = p05_confusion_metrics,
    aes(
      x = 2,
      y = 3.65,
      label = Metric_Label
    ),
    inherit.aes = FALSE,
    size = 3.0,
    colour = "grey20"
  ) +
  facet_grid(
    rows = vars(Dose_Metric),
    cols = vars(Kinetic_Approach_Short),
    scales = "fixed",
    switch = "y"
  ) +
  scale_fill_gradient(
    low = "#F2F2F2",
    high = "#0072B2",
    limits = c(0, 100),
    name = "Row percentage"
  ) +
  scale_x_discrete(
    limits = stot_group_levels,
    drop = FALSE
  ) +
  scale_y_discrete(
    limits = rev(stot_group_levels),
    drop = FALSE,
    expand = expansion(add = c(0.05, 0.40))
  ) +
  coord_fixed(
    ratio = 1
  ) +
  labs(
    title = "P05-based STOT-RE threshold agreement",
    subtitle = paste0(
      "Columns compare the three PBTK parameterisations; rows compare Cmax and ",
      "AUC-derived average concentration"
    ),
    x = "Predicted category from OED",
    y = "Observed harmonised category",
    caption = paste0(
      "OED <10 mg/kg bw/day = H372; 10-100 = H373; ",
      ">100 = No Class. Cells show row percentages and counts."
    )
  ) +
  theme_classic(base_size = 10) +
  theme(
    strip.background = element_rect(fill = "grey94", colour = "grey55"),
    strip.text = element_text(face = "bold", size = 10),
    axis.text = element_text(face = "bold", colour = "black", size = 8.5),
    axis.ticks = element_blank(),
    panel.border = element_rect(fill = NA, colour = "grey55"),
    plot.title = element_text(face = "bold", size = 15, hjust = 0.5),
    plot.subtitle = element_text(hjust = 0.5),
    plot.caption = element_text(size = 8, colour = "grey30", hjust = 0),
    legend.position = "right"
  )

# ----------------------------------------------------------------------------
# 23C. MATCHED UNDERPREDICTION AND TWO-PANEL SUMMARY FIGURE
# ----------------------------------------------------------------------------
# Both panels use exactly the same 0-100% axis, colours, shapes and dodging.
# The left panel represents false-positive STOT-RE assignments, the right panel
# false-negative assignments to No Class.

prediction_comparison_data <- bind_rows(
  overprediction_summary %>%
    transmute(POD_Type, Kinetic_Approach, Dose_Metric,
              Error_Type = "A. Overprediction",
              Error_Percent = Overprediction_Percent),
  underprediction_summary %>%
    transmute(POD_Type, Kinetic_Approach, Dose_Metric,
              Error_Type = "B. Underprediction",
              Error_Percent = Underprediction_Percent)
) %>%
  mutate(
    POD_Type = factor(as.character(POD_Type), levels = rev(pod_levels)),
    Kinetic_Approach = factor(as.character(Kinetic_Approach),
                              levels = kinetic_approach_plot_levels),
    Dose_Metric = factor(as.character(Dose_Metric),
                         levels = dose_metric_levels),
    Error_Type = factor(Error_Type,
                        levels = c("A. Overprediction", "B. Underprediction")),
    Plot_Group = interaction(Kinetic_Approach, Dose_Metric, drop = TRUE)
  )

make_prediction_comparison_plot <- function(data = prediction_comparison_data) {
  ggplot(data, aes(x = Error_Percent, y = POD_Type,
                   colour = Kinetic_Approach, fill = Kinetic_Approach,
                   shape = Dose_Metric, group = Plot_Group)) +
    geom_vline(xintercept = seq(10, 100, 10), colour = "grey80",
               linewidth = 0.35, linetype = "dashed") +
    geom_vline(xintercept = 0, colour = "grey45", linewidth = 0.55) +
    geom_point(position = position_dodge(width = 0.68),
               size = 3.6, stroke = 0.90) +
    geom_text(aes(label = sprintf("%.1f%%", Error_Percent)),
              position = position_dodge(width = 0.68),
              hjust = -0.45, size = 3.2, fontface = "bold",
              show.legend = FALSE) +
    facet_wrap(~ Error_Type, nrow = 1, scales = "fixed") +
    scale_colour_manual(values = approach_colours,
                        breaks = kinetic_approach_plot_levels,
                        labels = kinetic_approach_short[kinetic_approach_plot_levels],
                        name = "PBTK parameterisation") +
    scale_fill_manual(values = approach_colours, guide = "none") +
    scale_shape_manual(values = metric_shapes, name = "Dose metric") +
    scale_x_continuous(breaks = seq(0, 100, 10),
                       labels = label_number(accuracy = 1, suffix = "%"),
                       expand = expansion(mult = c(0.01, 0.03))) +
    coord_cartesian(xlim = c(0, 100), clip = "off") +
    labs(
      title = "STOT-RE overprediction and underprediction",
      subtitle = "All three PODs, PBTK parameterisations and dose metrics",
      x = "Chemicals assigned to the incorrect hazard grouping (%)",
      y = "Bioactivity point of departure",
      caption = paste0(
        "Overprediction: actual No Class. predicted H372/H373 (n = 388). ",
        "Underprediction: actual H372/H373 predicted No Class. (n = 371)."
      )
    ) +
    theme_classic(base_size = 11) +
    theme(
      strip.background = element_rect(fill = "grey94", colour = "grey55"),
      strip.text = element_text(face = "bold"),
      panel.border = element_rect(fill = NA, colour = "grey55"),
      legend.position = "top",
      plot.title = element_text(face = "bold", hjust = 0.5),
      plot.subtitle = element_text(hjust = 0.5),
      plot.caption = element_text(hjust = 0, colour = "grey30"),
      plot.margin = margin(t = 10, r = 48, b = 15, l = 12, unit = "pt")
    )
}

prediction_comparison_plot <- make_prediction_comparison_plot()
# 24. SAVE MAIN FIGURES
# ----------------------------------------------------------------------------

figure_manifest <- bind_rows(
  save_plot_formats(cohort_overview_plot, "Figure_01_Cohort_overview", 12, 6.2) %>%
    mutate(Figure = "Figure 1: Cohort"),
  save_plot_formats(assay_coverage_plot, "Figure_02_Assay_coverage", 12, 6) %>%
    mutate(Figure = "Figure 2: Assay coverage"),
  save_plot_formats(p05_distribution_plot, "Figure_03_P05_OED_distributions", 12, 9) %>%
    mutate(Figure = "Figure 3: P05 OED distributions"),
  save_plot_formats(fold_difference_plot, "Figure_04_Geometric_mean_fold_difference", 12, 7) %>%
    mutate(Figure = "Figure 4: Geometric mean separation"),
  save_plot_formats(auc_forest_plot, "Figure_05_ROC_area", 12, 7) %>%
    mutate(Figure = "Figure 5: ROC area"),
  save_plot_formats(p05_confusion_plot, "Figure_06_P05_confusion_matrices", 12, 10) %>%
    mutate(Figure = "Figure 6: Confusion matrices"),
  save_plot_formats(prediction_comparison_plot, "Figure_07_Overprediction_vs_Underprediction", 18, 8.5) %>%
    mutate(Figure = "Figure 7: Prediction errors"),
  save_plot_formats(p05_oed_shift_plot, "Figure_08_P05_OED_shift_median_IQR", 12, 5.5) %>%
    mutate(Figure = "Figure 8: Class-specific OED changes")
) %>% select(Figure, Format, File, Path)

# Publication supplementary tables: focused, reproducible selections.
# S1: pooled and within-class Spearman correlations for P05/OPERA/Cmax.
supp_table_s1 <- coverage_spearman_primary %>%
  select(Correlation_Group, Predictor, N_Chemicals,
         Spearman_Rho, P_Value, P_Adjust_BH)

# S2: P05/OPERA/Cmax full versus restricted ROC, with denominators.
supp_table_s2 <- auc_results %>%
  filter(as.character(POD_Type) == "P05",
         as.character(Kinetic_Approach) == "OPERA-informed kinetics",
         as.character(Dose_Metric) == "Cmax overall") %>%
  select(Comparison_Label, Full_N_Positive = N_Positive,
         Full_N_NoClass = N_NoClass, Full_ROC_Area = AUC) %>%
  left_join(
    coverage_restricted_roc %>%
      filter(as.character(POD_Type) == "P05",
             as.character(Kinetic_Approach) == "OPERA-informed kinetics",
             as.character(Dose_Metric) == "Cmax overall") %>%
      select(Comparison_Label, Restricted_N_Positive = N_Positive,
             Restricted_N_NoClass = N_NoClass,
             Restricted_ROC_Area = ROC_Area),
    by = "Comparison_Label"
  ) %>%
  mutate(Minimum_Tested_Assays = coverage_cutoff)

# S3: original/centered No-Class overprediction, P05, both dose metrics.
supp_table_s3 <- centered_overprediction %>%
  filter(as.character(POD_Type) == "P05") %>%
  select(Kinetic_Approach, Dose_Metric, Centering,
         N_NoClass, Overprediction_Percent) %>%
  pivot_wider(names_from = Centering,
              values_from = Overprediction_Percent) %>%
  arrange(Dose_Metric, Kinetic_Approach)

# S4: all 18 ordered-trend results across three STOT-RE classes.
supp_table_s4 <- jt_results %>%
  select(POD_Type, Dose_Metric, Kinetic_Approach, N_Total,
         JT_Proportion, Kendall_Tau, P_Adjust_BH)

if (nrow(supp_table_s1) != 8L || nrow(supp_table_s2) != 2L ||
    nrow(supp_table_s3) != 6L || nrow(supp_table_s4) != 18L) {
  stop("Supplementary table validation failed (expected 8, 2, 6, 18 rows).")
}

# ----------------------------------------------------------------------------
# 25. EXCEL EXPORT
# ----------------------------------------------------------------------------

analysis_settings <- tibble(
  Setting = c(
    "Primary paired cohort",
    "Kinetic approaches",
    "POD types",
    "Internal-dose metrics",
    "AUC-derived average equation",
    "Bootstrap replicates",
    "STOT-RE ordering",
    "Threshold mapping",
    "Duplicate DTXSID handling",
    "Pairwise AUC contrasts",
    "Figure 04 scaling",
    "Figure 07 layout",
    "Automatic best-setting selection"
  ),
  Value = c(
    "Complete successful simulations in all three PBTK workbooks",
    paste(kinetic_approach_levels, collapse = "; "),
    paste(pod_levels, collapse = "; "),
    paste(dose_metric_levels, collapse = "; "),
    "auc_model_output / simulation_days",
    as.character(bootstrap_replicates),
    "H372 < H373 < No Class.",
    "OED <10=H372; 10-100 inclusive=H373; >100=No Class.",
    "Classification strings combined; AC50 summaries collapsed by DTXSID median",
    "Partial minus complete default; OPERA minus partial; OPERA minus complete default",
    "Linear fold-difference axis 0-15, ticks every 2; 1-fold and 10-fold references",
    "Two panels: overprediction and underprediction",
    "None"
  )
)

excel_safe <- function(x) {
  x %>%
    mutate(across(where(is.factor), as.character)) %>%
    select(-where(is.list))
}

exports <- list(
  Table_S1_Spearman = supp_table_s1,
  Table_S2_Coverage_ROC = supp_table_s2,
  Table_S3_Centering = supp_table_s3,
  Table_S4_JT = supp_table_s4,
  Underprediction_Summary = underprediction_summary,
  STOT_Underprediction_Data = stot_underprediction_data,
  Prediction_Plot_Data = prediction_comparison_data,
  Assay_Coverage = assay_coverage,
  Assay_Coverage_Summary = assay_coverage_summary,
  Coverage_Cutoff = coverage_cutoff_table,
  Coverage_Group_Counts = coverage_group_counts,
  Coverage_Kruskal = coverage_kruskal,
  Coverage_Correlations = coverage_spearman_results,
  Coverage_Spearman_P05 = coverage_spearman_primary,
  Coverage_Cohort = assay_coverage_cohort,
  Coverage_Restricted_ROC = coverage_restricted_roc,
  Centering_QA = centering_qa,
  Centered_Confusion_Metrics = centered_confusion_metrics,
  Centered_Confusion_Cells = centered_confusion_cells,
  Centered_Overprediction = centered_overprediction,
  Centered_Impact = centered_impact,
  Centered_OED_Data = centered_oed_data,
  Paired_Log_OED_Shift = paired_oed_log_shift,
  Log_OED_Shift_Summary = oed_shift_summary,
  Log_OED_Shift_Chemicals = oed_shift_chemical_data,
  All_Paired_Shift_Contrasts = paired_oed_log_shift_summary,
  Analysis_Settings = analysis_settings,
  Cohort_Overview = overview_counts,
  TD_Duplicate_Audit = td_duplicate_audit,
  Pair_Status_Counts = pair_status_counts,
  Hazard_Class_Counts = hazard_class_counts,
  Simulation_Pair_Audit = simulation_pair_audit,
  Performance_Summary = performance_summary,
  AUC_Results = auc_results,
  Fold_Bootstrap_CI = fold_ci_audit,
  Pairwise_Delta_AUC = pairwise_delta_auc_results,
  OPERA_vs_Partial_Delta = delta_auc_results,
  JT_Results = jt_results,
  Confusion_Metrics = confusion_metrics,
  Confusion_Cells = confusion_cells,
  Confusion_Classified = confusion_classified_data,
  Overprediction_Summary = overprediction_summary,
  Overpred_Denom_Audit = overprediction_denominator_audit,
  NoClass_Prediction_Data = no_class_overprediction_data,
  Paired_OED_Summary = paired_oed_summary,
  Paired_OED_Data = paired_oed_data,
  Figure_Manifest = figure_manifest,
  Analysis_Data = analysis_data,
  Complete_Default_Results = complete_default_results,
  Partial_Results_Audit = partial_results,
  OPERA_Results_Audit = opera_results,
  Complete_Default_Duplicates = complete_default_import$Duplicate_Audit,
  Partial_TK_Duplicates = partial_import$Duplicate_Audit,
  OPERA_TK_Duplicates = opera_import$Duplicate_Audit,
  Common_TD_Cohort = common_td
) %>%
  map(excel_safe)

if (anyDuplicated(names(exports)) > 0L) {
  stop("Duplicate Excel sheet names detected.")
}
if (any(nchar(names(exports)) > 31L)) {
  stop("Excel sheet name(s) exceed 31 characters: ",
       paste(names(exports)[nchar(names(exports)) > 31L], collapse = ", "))
}

wb <- createWorkbook(
  creator = "Philipp Demuth"
)

header_style <- createStyle(
  fontColour = "#FFFFFF",
  fgFill = "#1F4E78",
  halign = "center",
  valign = "center",
  textDecoration = "bold"
)

decimal_style <- createStyle(
  numFmt = "0.00000"
)

add_output_sheet <- function(workbook, sheet_name, data) {
  if (nchar(sheet_name) > 31L) {
    stop("Excel sheet name exceeds 31 characters: ", sheet_name)
  }

  addWorksheet(
    workbook,
    sheetName = sheet_name,
    gridLines = FALSE
  )

  writeData(
    workbook,
    sheet = sheet_name,
    x = data,
    headerStyle = header_style,
    withFilter = TRUE
  )

  freezePane(
    workbook,
    sheet = sheet_name,
    firstActiveRow = 2L
  )

  if (ncol(data) > 0L) {
    widths <- if (
      sheet_name %in% c(
        "Analysis_Data",
        "Paired_OED_Data",
        "Confusion_Classified"
      )
    ) 15 else "auto"

    setColWidths(
      workbook,
      sheet = sheet_name,
      cols = seq_len(ncol(data)),
      widths = widths
    )
  }

  numeric_columns <- which(
    vapply(data, is.numeric, logical(1))
  )

  if (length(numeric_columns) > 0L && nrow(data) > 0L) {
    addStyle(
      workbook,
      sheet = sheet_name,
      style = decimal_style,
      rows = 2:(nrow(data) + 1L),
      cols = numeric_columns,
      gridExpand = TRUE,
      stack = TRUE
    )
  }
}

# Three thematic workbooks, each with multiple accessible worksheets.
# All calculations are executed once and shared; no separate cohort selection.
primary_names <- c(
  "Analysis_Settings", "Cohort_Overview", "Hazard_Class_Counts",
  "Performance_Summary", "AUC_Results", "Pairwise_Delta_AUC",
  "Fold_Bootstrap_CI", "JT_Results", "Paired_OED_Summary",
  "Confusion_Metrics", "Confusion_Cells", "Overprediction_Summary",
  "Underprediction_Summary",
  "Figure_Manifest"
)
coverage_names <- c(
  "Assay_Coverage", "Assay_Coverage_Summary", "Coverage_Cutoff",
  "Coverage_Group_Counts", "Coverage_Kruskal", "Coverage_Correlations",
  "Coverage_Spearman_P05", "Coverage_Cohort", "Coverage_Restricted_ROC"
)
centering_names <- c(
  "Centering_QA", "Centered_Confusion_Metrics", "Centered_Confusion_Cells",
  "Centered_Overprediction", "Centered_Impact", "Centered_OED_Data",
  "Paired_Log_OED_Shift", "Log_OED_Shift_Summary",
  "Log_OED_Shift_Chemicals", "All_Paired_Shift_Contrasts",
  "Analysis_Data", "Paired_OED_Data", "Common_TD_Cohort",
  "Simulation_Pair_Audit", "TD_Duplicate_Audit",
  "Complete_Default_Duplicates", "Partial_TK_Duplicates",
  "OPERA_TK_Duplicates", "Complete_Default_Results",
  "Partial_Results_Audit", "OPERA_Results_Audit",
  "Pair_Status_Counts", "Overpred_Denom_Audit",
  "Confusion_Classified", "NoClass_Prediction_Data",
  "STOT_Underprediction_Data", "Prediction_Plot_Data",
  
  "OPERA_vs_Partial_Delta"
)
supplementary_names <- c(
  "Table_S1_Spearman", "Table_S2_Coverage_ROC",
  "Table_S3_Centering", "Table_S4_JT"
)
workbook_groups <- list(
  "01_Primary" = primary_names,
  "02_Assay_Coverage" = coverage_names,
  "03_Centering_and_Audit" = centering_names,
  "04_Supplementary_Tables" = supplementary_names
)
all_export_names <- unlist(workbook_groups, use.names = FALSE)
if (anyDuplicated(all_export_names) ||
    !setequal(all_export_names, names(exports))) {
  stop("Workbook partition mismatch: every exported sheet must occur exactly once.")
}
output_workbooks <- setNames(
  file.path(output_dir, paste0("STOT_RE_publication_", names(workbook_groups), ".xlsx")),
  names(workbook_groups)
)
for (book_name in names(workbook_groups)) {
  workbook <- createWorkbook(creator = "Philipp Demuth")
  for (sheet_name in workbook_groups[[book_name]]) {
    add_output_sheet(workbook, sheet_name, exports[[sheet_name]])
  }
  saveWorkbook(workbook, file = output_workbooks[[book_name]], overwrite = TRUE)
}
if (!all(file.exists(output_workbooks))) {
  stop("One or more output workbooks were not created.")
}
output_workbook <- output_workbooks[["01_Primary"]]

# ----------------------------------------------------------------------------
# 26. FINAL VALIDATION AND CONSOLE OUTPUT
# ----------------------------------------------------------------------------

missing_figure_files <- figure_manifest %>%
  filter(!file.exists(Path))

if (nrow(missing_figure_files) > 0L) {
  stop(
    "The following figure files were not created: ",
    paste(missing_figure_files$File, collapse = ", ")
  )
}

cat("\n============================================================\n")
cat("STOT-RE three-PBTK-parameterisation analysis complete\n")
cat("============================================================\n\n")
cat("Input directory:\n", input_dir, "\n\n", sep = "")
cat(
  "Duplicated TD DTXSIDs collapsed: ",
  nrow(td_duplicate_audit),
  "\n",
  sep = ""
)
cat(
  "Common complete three-model kinetic cohort: ",
  length(common_dtxsids),
  "\n",
  sep = ""
)
cat(
  "Common STOT-RE analysis cohort: ",
  n_distinct(common_td$DTXSID),
  "\n\n",
  sep = ""
)
cat("Hazard-class counts:\n")
print(hazard_class_counts)
cat("\nOutput workbooks:\n")
print(output_workbooks)
cat("Figures saved to:\n", output_dir, "\n\n", sep = "")
cat("No automatic best-setting selection was performed.\n")
