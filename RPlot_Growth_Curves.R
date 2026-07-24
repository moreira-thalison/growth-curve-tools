#!/usr/bin/env Rscript

# =============================================================================
# This is a Claude-Assisted Project made by Thalison R Moreira, Brazil
#
# Growth & Dose-Response Curve Plotter
# -----------------------------------------------------------------------------
# A single command-line R tool that (1) builds tidy data templates for
# microbial growth and BPS dose-response experiments and (2) plots growth
# curves (value vs time) and dose-response curves (value vs drug concentration,
# optionally log-scaled and normalized to the no-drug control) from tidy Excel
# files. Developed for the CRISPR-mutant strain panel (OSU442, Are1, Are2,
# Ure1, Sre1, Nit3) at LBM-UFG.
#
# Author: Thalison R Moreira  -  https://github.com/moreira-thalison
# Lab:    LBM-UFG             -  https://github.com/LBM-UFG
# Assisted by: Claude (Anthropic), via Claude Code.
# =============================================================================

suppressPackageStartupMessages({
  library(dplyr)
  library(ggplot2)
  library(openxlsx)
})

#' Print the command-line usage/help text (Portuguese) and a couple of examples.
#' Called when no arguments are given, on `--help`, or when `--input` is missing.
print_help <- function() {
  cat(
    paste(
      "Uso:",
      "  Rscript RPlot_Growth_Curves.R [--mode plot|template] [opcoes]",
      "",
      "Ha dois modos:",
      "  --mode plot      (padrao) Gera a figura da curva a partir de um .xlsx.",
      "  --mode template  Gera um template tidy (.xlsx) para um experimento de dose-resposta.",
      "",
      "== Modo plot ==",
      "  Rscript RPlot_Growth_Curves.R --input arquivo.xlsx [--sheet aba] [--output fig.png] [--title titulo]",
      "    [--group_by group,timepoint] [--filter_groups_out g1,g2] [--filter_timepoint 144]",
      "    [--log_x] [--normalize_to_control] [--facet_wrap group] [--facet_ncol 3]",
      "",
      "  --input        Caminho para o .xlsx. Obrigatorio no modo plot.",
      "  --sheet        Nome da aba. Opcional; se omitido, usa a primeira aba.",
      "  --output       Arquivo de saida da figura. Padrao: growth_curve.png",
      "  --title        Titulo do grafico. Padrao: Growth curve",
      "  --group_by     Duas colunas separadas por virgula: a 1a vira a serie; a 2a, o eixo x.",
      "                 Padrao: group,timepoint. Para dose-resposta use: group,drug_conc",
      "  --filter_groups_out  Lista (virgula) de valores da coluna group a excluir.",
      "  --filter_timepoint   Mantem apenas as linhas deste timepoint (util na dose-resposta).",
      "  --log_x        Usa escala log10 no eixo x (drop de x<=0). Para curvas de dose-resposta.",
      "  --normalize_to_control  Divide cada value pela media do controle (treatment==control",
      "                 ou drug_conc==0) no mesmo grupo/pH/timepoint -> crescimento relativo.",
      "  --facet_wrap   Ativa facet_wrap por uma coluna agregada valida.",
      "  --facet_ncol   Numero de colunas no facet_wrap. Opcional.",
      "",
      "== Modo template (gera .xlsx) ==",
      "  Rscript RPlot_Growth_Curves.R --mode template [opcoes]  (padroes = experimento BPS atual)",
      "",
      "  --groups       Lista de grupos (virgula). Padrao: OSU442,Are1,Are2,Ure1,Sre1,Nit3",
      "  --tp_start     Primeiro timepoint. Padrao: 0",
      "  --tp_end       Ultimo timepoint. Padrao: 144",
      "  --tp_step      Intervalo entre timepoints. Padrao: 24",
      "  --timepoints   Lista explicita de timepoints (sobrepoe tp_start/end/step). Ex: 0,24,48",
      "  --conc_start   Concentracao mais alta da serie. Padrao: 600",
      "  --conc_factor  Fator de diluicao serial. Padrao: 3",
      "  --conc_levels  Quantidade de niveis de teste (com droga). Padrao: 8",
      "  --conc_round   Casas decimais para arredondar as concentracoes. Padrao: 2",
      "  --ph           Lista de pH (virgula). Padrao: 5.5",
      "  --reps_test    Replicatas das linhas de teste. Padrao: 3",
      "  --reps_control Replicatas das linhas de controle. Padrao: 4",
      "  --output       .xlsx de saida. Padrao: Dose_response_template.xlsx",
      "  --sheet        Nome da aba. Padrao: Dose_response",
      "",
      "  --help         Mostra esta mensagem e encerra.",
      "",
      "Exemplos:",
      "  Rscript RPlot_Growth_Curves.R --input Growth_curve.xlsx",
      "  Rscript RPlot_Growth_Curves.R --input Growth_curve_ph5_e_ph7.xlsx --group_by pH,timepoint --facet_wrap group --facet_ncol 3",
      "  Rscript RPlot_Growth_Curves.R --mode template",
      "  Rscript RPlot_Growth_Curves.R --mode template --groups OSU442,Are1 --ph 5.5,7 --reps_test 4",
      "  Rscript RPlot_Growth_Curves.R --input Dose_response_template.xlsx --sheet Dose_response \\",
      "    --group_by group,drug_conc --filter_timepoint 144 --log_x --normalize_to_control \\",
      "    --output dose_response_144h.png --title \"BPS dose-response (144 h)\"",
      sep = "\n"
    )
  )
  cat("\n")
}

#' Parse `commandArgs()` into a validated options list.
#'
#' Fills in defaults, coerces `--flag value` pairs, toggles boolean flags
#' (`--log_x`, `--normalize_to_control`), and validates mode-specific arguments.
#' In `template` mode it swaps in template-appropriate output/sheet defaults and
#' returns early; in `plot` mode it enforces that `--input` and a two-column
#' `--group_by` are present.
#'
#' @param args Character vector of raw CLI arguments.
#' @return A named list of resolved options.
parse_args <- function(args) {
  defaults <- list(
    mode = "plot",
    # --- modo plot ---
    input = NULL,
    output = "growth_curve.png",
    title = "Growth curve",
    sheet = NULL,
    group_by = "group,timepoint",
    filter_groups_out = NULL,
    filter_timepoint = NULL,
    facet_wrap = NULL,
    facet_ncol = NULL,
    log_x = FALSE,
    normalize_to_control = FALSE,
    # --- modo template ---
    groups = "OSU442,Are1,Are2,Ure1,Sre1,Nit3",
    tp_start = "0",
    tp_end = "144",
    tp_step = "24",
    timepoints = NULL,
    conc_start = "600",
    conc_factor = "3",
    conc_levels = "8",
    conc_round = "2",
    ph = "5.5",
    reps_test = "3",
    reps_control = "4"
  )

  boolean_flags <- c("log_x", "normalize_to_control")

  if (length(args) == 0 || "--help" %in% args) {
    print_help()
    quit(status = 0)
  }

  i <- 1
  while (i <= length(args)) {
    arg <- args[[i]]

    if (!startsWith(arg, "--")) {
      stop(sprintf("Argumento desconhecido: %s", arg), call. = FALSE)
    }

    key <- sub("^--", "", arg)

    if (!key %in% names(defaults)) {
      stop(sprintf("Opção desconhecida: --%s", key), call. = FALSE)
    }

    if (key %in% boolean_flags) {
      defaults[[key]] <- TRUE
      i <- i + 1
      next
    }

    if (i == length(args) || startsWith(args[[i + 1]], "--")) {
      stop(sprintf("Valor ausente para --%s", key), call. = FALSE)
    }

    defaults[[key]] <- args[[i + 1]]
    i <- i + 2
  }

  if (!defaults$mode %in% c("plot", "template")) {
    stop("--mode deve ser 'plot' ou 'template'.", call. = FALSE)
  }

  # ---- Modo template: ajusta defaults dependentes de modo e retorna ----
  if (defaults$mode == "template") {
    if (identical(defaults$output, "growth_curve.png")) {
      defaults$output <- "Dose_response_template.xlsx"
    }
    if (is.null(defaults$sheet)) {
      defaults$sheet <- "Dose_response"
    }
    return(defaults)
  }

  # ---- Validacao do modo plot ----
  if (is.null(defaults$input)) {
    print_help()
    stop("\nO argumento --input e obrigatorio.", call. = FALSE)
  }

  defaults$group_by <- trimws(strsplit(defaults$group_by, ",", fixed = TRUE)[[1]])
  if (length(defaults$group_by) != 2 || any(defaults$group_by == "")) {
    stop("O argumento --group_by deve conter exatamente duas colunas separadas por virgula.", call. = FALSE)
  }

  if (!is.null(defaults$filter_groups_out)) {
    defaults$filter_groups_out <- trimws(strsplit(defaults$filter_groups_out, ",", fixed = TRUE)[[1]])
    defaults$filter_groups_out <- defaults$filter_groups_out[defaults$filter_groups_out != ""]

    if (length(defaults$filter_groups_out) == 0) {
      stop("O argumento --filter_groups_out deve conter ao menos um valor valido da coluna group.", call. = FALSE)
    }
  }

  if (!is.null(defaults$filter_timepoint)) {
    defaults$filter_timepoint <- suppressWarnings(as.numeric(defaults$filter_timepoint))
    if (is.na(defaults$filter_timepoint)) {
      stop("O argumento --filter_timepoint deve ser numerico.", call. = FALSE)
    }
  }

  if (!is.null(defaults$facet_ncol)) {
    defaults$facet_ncol <- suppressWarnings(as.integer(defaults$facet_ncol))
    if (is.na(defaults$facet_ncol) || defaults$facet_ncol <= 0) {
      stop("O argumento --facet_ncol deve ser um inteiro positivo.", call. = FALSE)
    }
  }

  defaults
}

# ============================================================================
# Modo template: geracao do .xlsx tidy de dose-resposta
# ============================================================================

#' Split a comma-separated string into a trimmed vector, dropping empty entries.
split_csv <- function(x) {
  vals <- trimws(strsplit(x, ",", fixed = TRUE)[[1]])
  vals[vals != ""]
}

#' Coerce a value (or vector) to numeric, erroring with the option `name` if any
#' element is non-numeric. Used to validate template CLI arguments.
parse_num <- function(x, name) {
  v <- suppressWarnings(as.numeric(x))
  if (any(is.na(v))) {
    stop(sprintf("Valor numerico invalido em --%s: %s", name, paste(x, collapse = ",")), call. = FALSE)
  }
  v
}

#' Build the timepoint vector for a template: either the explicit `--timepoints`
#' list, or a regular sequence from `--tp_start` to `--tp_end` by `--tp_step`.
build_timepoints <- function(opts) {
  if (!is.null(opts$timepoints)) {
    return(sort(unique(parse_num(split_csv(opts$timepoints), "timepoints"))))
  }
  start <- parse_num(opts$tp_start, "tp_start")
  end <- parse_num(opts$tp_end, "tp_end")
  step <- parse_num(opts$tp_step, "tp_step")
  if (step <= 0) stop("--tp_step deve ser positivo.", call. = FALSE)
  if (end < start) stop("--tp_end deve ser >= --tp_start.", call. = FALSE)
  seq(from = start, to = end, by = step)
}

#' Build the serial-dilution test concentrations: `conc_start / conc_factor^k`
#' for k = 0..(conc_levels-1), rounded to `--conc_round` decimals.
build_concentrations <- function(opts) {
  start <- parse_num(opts$conc_start, "conc_start")
  factor <- parse_num(opts$conc_factor, "conc_factor")
  levels <- parse_num(opts$conc_levels, "conc_levels")
  digits <- parse_num(opts$conc_round, "conc_round")
  if (factor <= 0) stop("--conc_factor deve ser positivo.", call. = FALSE)
  if (levels < 1) stop("--conc_levels deve ser >= 1.", call. = FALSE)
  round(start / (factor ^ (0:(levels - 1))), digits)
}

#' Generate a tidy dose-response template `.xlsx` (blank `value` column) and
#' write it to disk.
#'
#' Expands the full grid of test rows (each group x pH x timepoint x
#' concentration x replicate) plus zero-dose control rows, builds a
#' human-readable `name` per row, orders the sheet, and prints a summary.
#'
#' @param opts Parsed options list (see [parse_args()]).
generate_template <- function(opts) {
  groups <- split_csv(opts$groups)
  if (length(groups) == 0) stop("--groups nao pode ser vazio.", call. = FALSE)
  phs <- parse_num(split_csv(opts$ph), "ph")
  timepoints <- build_timepoints(opts)
  test_conc <- build_concentrations(opts)
  reps_test <- parse_num(opts$reps_test, "reps_test")
  reps_control <- parse_num(opts$reps_control, "reps_control")

  # Linhas de teste (com droga): cada concentracao de teste, reps_test replicatas.
  test_rows <- expand.grid(
    group = groups,
    pH = phs,
    timepoint = timepoints,
    drug_conc = test_conc,
    rep = seq_len(reps_test),
    stringsAsFactors = FALSE
  )
  test_rows$treatment <- "test"

  # Linhas de controle (sem droga): drug_conc = 0, reps_control replicatas.
  control_rows <- expand.grid(
    group = groups,
    pH = phs,
    timepoint = timepoints,
    drug_conc = 0,
    rep = seq_len(reps_control),
    stringsAsFactors = FALSE
  )
  control_rows$treatment <- "control"

  data <- rbind(test_rows, control_rows)
  data$value <- NA_real_   # template: value em branco
  data$name <- paste0(
    data$group, "_", data$treatment,
    "_c", data$drug_conc,
    "_pH", data$pH,
    "_t", data$timepoint,
    "_r", data$rep
  )

  # Base primeiro, depois colunas extras.
  data <- data[, c("name", "group", "pH", "timepoint", "value", "rep",
                   "drug_conc", "treatment")]
  data <- data[order(data$group, data$treatment, -data$drug_conc,
                     data$timepoint, data$rep), ]
  rownames(data) <- NULL

  write.xlsx(data, file = opts$output, sheetName = opts$sheet, overwrite = TRUE)

  message(sprintf("Template salvo em: %s (aba '%s')", opts$output, opts$sheet))
  message(sprintf("Linhas: %d  |  teste: %d  |  controle: %d",
                  nrow(data), sum(data$treatment == "test"),
                  sum(data$treatment == "control")))
  message(sprintf("Grupos: %s", paste(groups, collapse = ", ")))
  message(sprintf("pH: %s", paste(phs, collapse = ", ")))
  message(sprintf("Timepoints: %s", paste(timepoints, collapse = ", ")))
  message(sprintf("Concentracoes de teste: %s (+ 0 controle)",
                  paste(test_conc, collapse = ", ")))
}

# ============================================================================
# Modo plot
# ============================================================================

#' Read a tidy `.xlsx`, check the required columns, coerce types, and drop
#' incomplete rows.
#'
#' Requires the base columns `name`, `group`, `rep`, `timepoint`, `value`;
#' errors listing any missing ones. Rows with NA in group/rep/timepoint/value
#' are removed (an all-blank `value` template triggers a helpful error).
#'
#' @param file_path Path to the Excel workbook.
#' @param sheet_name Optional sheet name; first sheet if NULL.
#' @return A cleaned data frame with typed columns.
load_and_validate_data <- function(file_path, sheet_name = NULL) {
  required_cols <- c("name", "group", "rep", "timepoint", "value")

  data <- tryCatch(
    {
      if (is.null(sheet_name)) {
        read.xlsx(file_path, colNames = TRUE)
      } else {
        read.xlsx(file_path, sheet = sheet_name, colNames = TRUE)
      }
    },
    error = function(e) {
      stop(sprintf("Erro ao ler o arquivo Excel: %s", e$message), call. = FALSE)
    }
  )

  missing_cols <- setdiff(required_cols, names(data))
  if (length(missing_cols) > 0) {
    stop(
      paste0(
        "Colunas ausentes no Excel: ", paste(sort(missing_cols), collapse = ", "), "\n",
        "Colunas esperadas: ", paste(sort(required_cols), collapse = ", ")
      ),
      call. = FALSE
    )
  }

  clean_data <- data |>
    mutate(
      group = as.character(group),
      rep = as.character(rep),
      timepoint = suppressWarnings(as.numeric(timepoint)),
      value = suppressWarnings(as.numeric(value))
    ) |>
    filter(
      !is.na(group),
      !is.na(rep),
      !is.na(timepoint),
      !is.na(value)
    )

  if (nrow(clean_data) == 0) {
    stop("Após a limpeza, não restaram dados válidos. (No template a coluna 'value' esta vazia; preencha as leituras antes de plotar.)", call. = FALSE)
  }

  clean_data
}

#' Auto-repair a common data-entry mistake: readings typed without a decimal
#' separator (e.g. `1167` meant as `1.167`). Any `value >= 10` is divided by
#' 1000 and a preview of the corrections is reported.
normalize_decimal_values <- function(data) {
  suspicious_idx <- which(!is.na(data$value) & data$value >= 10)

  if (length(suspicious_idx) == 0) {
    return(data)
  }

  original_values <- data$value[suspicious_idx]
  data$value[suspicious_idx] <- data$value[suspicious_idx] / 1000

  preview <- data.frame(
    original = head(original_values, 10),
    corrected = head(data$value[suspicious_idx], 10)
  )

  message(
    paste(
      "Valores suspeitos em 'value' foram corrigidos automaticamente dividindo por 1000.",
      "Isso insere o separador decimal em entradas como '1167' -> '1.167'.",
      sprintf("Total de valores corrigidos: %d", length(suspicious_idx)),
      "Exemplos:",
      paste(capture.output(print(preview, row.names = FALSE)), collapse = "\n"),
      sep = "\n"
    )
  )

  data
}

#' Drop rows whose `group` is in `groups_to_remove` (from `--filter_groups_out`).
#' Errors if a requested group is absent or if the filter would empty the data.
filter_groups_out <- function(data, groups_to_remove = NULL) {
  if (is.null(groups_to_remove) || length(groups_to_remove) == 0) {
    return(data)
  }

  available_groups <- sort(unique(data$group))
  missing_groups <- setdiff(groups_to_remove, available_groups)

  if (length(missing_groups) > 0) {
    stop(
      sprintf(
        "Os seguintes grupos informados em --filter_groups_out nao existem na coluna group: %s",
        paste(missing_groups, collapse = ", ")
      ),
      call. = FALSE
    )
  }

  filtered_data <- data |>
    filter(!group %in% groups_to_remove)

  if (nrow(filtered_data) == 0) {
    stop("Todos os dados foram removidos por --filter_groups_out.", call. = FALSE)
  }

  message(
    sprintf(
      "Grupos removidos da coluna group: %s",
      paste(groups_to_remove, collapse = ", ")
    )
  )

  filtered_data
}

#' Keep only rows at a single `timepoint` (from `--filter_timepoint`), typically
#' used to reduce a time series to one snapshot for a dose-response plot.
filter_timepoint <- function(data, timepoint = NULL) {
  if (is.null(timepoint)) {
    return(data)
  }

  available <- sort(unique(data$timepoint))
  if (!timepoint %in% available) {
    stop(
      sprintf(
        "O timepoint %s informado em --filter_timepoint nao existe. Disponiveis: %s",
        timepoint, paste(available, collapse = ", ")
      ),
      call. = FALSE
    )
  }

  filtered_data <- data |>
    filter(timepoint == !!timepoint)

  if (nrow(filtered_data) == 0) {
    stop("Nenhum dado restou apos --filter_timepoint.", call. = FALSE)
  }

  message(sprintf("Mantido apenas o timepoint: %s", timepoint))
  filtered_data
}

#' Express each value as growth relative to its matching no-drug control.
#'
#' Controls are identified via the `treatment` column (== "control") or, failing
#' that, `drug_conc == 0`. A baseline mean is computed per group/pH/timepoint,
#' each value is divided by it, rows lacking a valid control are dropped, and the
#' control rows themselves are removed from the plotted set.
#'
#' @param data Cleaned data frame.
#' @param series_col Column that defines the plotted series (part of the baseline key).
#' @param facet_wrap_var Optional facet column, also added to the baseline key.
#' @return The data frame with normalized `value`s and controls removed.
normalize_to_control <- function(data, series_col, facet_wrap_var = NULL) {
  # Identifica linhas de controle: prioriza a coluna treatment; senao usa drug_conc == 0.
  if ("treatment" %in% names(data)) {
    is_control <- tolower(as.character(data$treatment)) == "control"
  } else if ("drug_conc" %in% names(data)) {
    is_control <- suppressWarnings(as.numeric(data$drug_conc)) == 0
  } else {
    stop("--normalize_to_control requer uma coluna 'treatment' ou 'drug_conc'.", call. = FALSE)
  }

  if (!any(is_control)) {
    stop("--normalize_to_control: nenhuma linha de controle encontrada.", call. = FALSE)
  }

  # Baseline calculado por grupo/pH/timepoint (as colunas que existirem).
  baseline_cols <- intersect(c(series_col, facet_wrap_var, "pH", "timepoint"), names(data))

  reference <- data[is_control, , drop = FALSE] |>
    group_by(across(all_of(baseline_cols))) |>
    summarise(ref_value = mean(value, na.rm = TRUE), .groups = "drop")

  data <- data |>
    left_join(reference, by = baseline_cols)

  missing_ref <- is.na(data$ref_value) | data$ref_value == 0
  if (any(missing_ref)) {
    message(sprintf(
      "Aviso: %d linha(s) sem controle valido para normalizar foram descartadas.",
      sum(missing_ref)
    ))
    data <- data[!missing_ref, , drop = FALSE]
  }

  data$value <- data$value / data$ref_value
  data$ref_value <- NULL

  # Remove as proprias linhas de controle (drug_conc == 0) do conjunto plotado.
  if ("drug_conc" %in% names(data)) {
    data <- data[suppressWarnings(as.numeric(data$drug_conc)) != 0, , drop = FALSE]
  } else {
    data <- data[tolower(as.character(data$treatment)) != "control", , drop = FALSE]
  }

  if (nrow(data) == 0) {
    stop("Nenhum dado restou apos a normalizacao pelo controle.", call. = FALSE)
  }

  message("Valores normalizados pela media do controle (crescimento relativo).")
  data
}

#' Remove rows with x <= 0 so a log10 x-axis is well defined (used with `--log_x`).
drop_nonpositive_x <- function(data, x_col) {
  if (!is.numeric(data[[x_col]])) {
    return(data)
  }
  keep <- data[[x_col]] > 0
  if (any(!keep)) {
    message(sprintf("Escala log: %d linha(s) com %s <= 0 foram removidas do eixo x.",
                    sum(!keep), x_col))
  }
  data[keep, , drop = FALSE]
}

#' Ensure the `--group_by` columns (and any `--facet_wrap` column) exist in the
#' data before plotting; error listing whichever are missing.
validate_plot_columns <- function(data, group_cols, facet_wrap_var = NULL) {
  missing_group_cols <- setdiff(group_cols, names(data))
  if (length(missing_group_cols) > 0) {
    stop(
      sprintf(
        "Colunas informadas em --group_by ausentes no arquivo: %s",
        paste(missing_group_cols, collapse = ", ")
      ),
      call. = FALSE
    )
  }

  if (!is.null(facet_wrap_var) && !facet_wrap_var %in% names(data)) {
    stop("A coluna informada em --facet_wrap nao existe no arquivo.", call. = FALSE)
  }
}

#' Map the two `--group_by` columns to plot roles: first -> series (color),
#' second -> x axis. Errors if `--facet_wrap` duplicates the series column.
#' Returns the series/x columns plus the set of columns to summarise over.
resolve_plot_columns <- function(data, group_cols, facet_wrap_var = NULL) {
  series_col <- group_cols[[1]]
  x_col <- group_cols[[2]]

  if (!is.null(facet_wrap_var) && identical(facet_wrap_var, series_col)) {
    stop(
      paste(
        "A coluna usada em --facet_wrap nao pode ser a mesma serie definida em --group_by.",
        sprintf("Voce informou serie = '%s' e facet = '%s'.", series_col, facet_wrap_var),
        "Exemplo valido: --group_by pH,timepoint --facet_wrap group",
        sep = "\n"
      ),
      call. = FALSE
    )
  }

  list(
    series_col = series_col,
    x_col = x_col,
    summary_cols = unique(c(series_col, x_col, facet_wrap_var))
  )
}

#' Collapse replicates to per-group summary stats (mean, SD, n) over
#' `summary_cols`; SD of single-observation groups is set to 0 for error bars.
summarize_data <- function(data, summary_cols) {
  data |>
    group_by(across(all_of(summary_cols))) |>
    summarise(
      mean_value = mean(value),
      sd_value = sd(value),
      n = n(),
      .groups = "drop"
    ) |>
    mutate(sd_value = ifelse(is.na(sd_value), 0, sd_value)) |>
    arrange(across(all_of(summary_cols)))
}

#' Draw and save the growth / dose-response figure (line + points + SD error
#' bars), and write it to `output_file` at 600 dpi.
#'
#' Adds a dashed reference line at y=1 when data are control-normalized, applies
#' a log10 x-axis when `log_x` is TRUE, and optionally facets by `facet_wrap_var`
#' (hiding the legend when the facet equals the series).
#'
#' @param summary_data Output of [summarize_data()].
#' @param output_file Path for the saved PNG.
#' @param series_col,x_col Series (color) and x-axis columns.
#' @param title Plot title.
#' @param facet_wrap_var,facet_ncol Optional faceting column and column count.
#' @param log_x,normalized Toggles for log x-axis and control-normalized y-axis.
plot_growth_curve <- function(summary_data, output_file, series_col, x_col, title = NULL,
                              facet_wrap_var = NULL, facet_ncol = NULL,
                              log_x = FALSE, normalized = FALSE) {
  x_values <- sort(unique(summary_data[[x_col]]))
  y_label <- if (normalized) "Growth relative to control" else "Growth"

  growth_curve_plot <- ggplot(
    summary_data,
    aes(
      x = .data[[x_col]],
      y = mean_value,
      color = .data[[series_col]],
      group = .data[[series_col]]
    )
  )

  if (normalized) {
    growth_curve_plot <- growth_curve_plot +
      geom_hline(yintercept = 1, linetype = "dashed", color = "grey50", linewidth = 0.4)
  }

  growth_curve_plot <- growth_curve_plot +
    geom_line(linewidth = 1.1) +
    geom_point(size = 2.3) +
    geom_errorbar(
      aes(ymin = mean_value - sd_value, ymax = mean_value + sd_value),
      width = 0.2,
      linewidth = 0.5
    ) +
    labs(
      title = title,
      x = x_col,
      y = y_label,
      color = series_col
    ) +
    theme_classic(base_size = 11) +
    theme(
      plot.title = element_text(face = "bold", hjust = 0.5),
      axis.title = element_text(face = "bold"),
      axis.text = element_text(color = "black"),
      legend.title = element_text(face = "bold"),
      legend.position = "right"
    )

  if (is.numeric(summary_data[[x_col]])) {
    if (log_x) {
      growth_curve_plot <- growth_curve_plot +
        scale_x_log10(breaks = x_values)
    } else {
      growth_curve_plot <- growth_curve_plot +
        scale_x_continuous(breaks = x_values)
    }
  }

  if (!is.null(facet_wrap_var)) {
    growth_curve_plot <- growth_curve_plot +
      facet_wrap(vars(.data[[facet_wrap_var]]), ncol = facet_ncol) +
      theme(
        strip.background = element_rect(
          fill = "grey95",
          color = "black",
          linewidth = 0.5
        ),
        strip.text = element_text(face = "bold"),
        panel.spacing = unit(1, "lines")
      )
  }

  if (!is.null(facet_wrap_var) && identical(facet_wrap_var, series_col)) {
    growth_curve_plot <- growth_curve_plot +
      theme(legend.position = "none")
  }

  ggsave(output_file, growth_curve_plot, width = 10, height = 6, dpi = 600)
  message(sprintf("Figura salva em: %s", output_file))
}

#' Entry point: parse arguments, dispatch to template or plot mode, and run the
#' plot pipeline (load -> clean -> filter -> normalize -> summarise -> plot).
#' Any error is reported and the process exits with status 1.
main <- function() {
  args <- commandArgs(trailingOnly = TRUE)

  tryCatch(
    {
      parsed_args <- parse_args(args)

      if (parsed_args$mode == "template") {
        generate_template(parsed_args)
        return(invisible(NULL))
      }

      data <- load_and_validate_data(parsed_args$input, parsed_args$sheet)
      data <- normalize_decimal_values(data)
      data <- filter_groups_out(data, parsed_args$filter_groups_out)
      data <- filter_timepoint(data, parsed_args$filter_timepoint)
      validate_plot_columns(data, parsed_args$group_by, parsed_args$facet_wrap)
      plot_cols <- resolve_plot_columns(data, parsed_args$group_by, parsed_args$facet_wrap)

      if (parsed_args$normalize_to_control) {
        data <- normalize_to_control(data, plot_cols$series_col, parsed_args$facet_wrap)
      }
      if (parsed_args$log_x) {
        data <- drop_nonpositive_x(data, plot_cols$x_col)
      }

      summary_data <- summarize_data(data, plot_cols$summary_cols)
      plot_growth_curve(
        summary_data,
        parsed_args$output,
        plot_cols$series_col,
        plot_cols$x_col,
        parsed_args$title,
        parsed_args$facet_wrap,
        parsed_args$facet_ncol,
        log_x = parsed_args$log_x,
        normalized = parsed_args$normalize_to_control
      )
    },
    error = function(e) {
      message(sprintf("Erro: %s", e$message))
      quit(status = 1)
    }
  )
}

main()
