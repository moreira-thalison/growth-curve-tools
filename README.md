# growth-curve-tools

> **This is a Claude-Assisted Project made by Thalison R Moreira.**

A single command-line **R** tool to build tidy data templates and plot
**microbial growth curves** and **BPS dose-response curves** from tidy Excel
files. Developed for the CRISPR-mutant strain panel (`OSU442`, `Are1`, `Are2`,
`Ure1`, `Sre1`, `Nit3`) studied at **[LBM-UFG](https://github.com/LBM-UFG)**.

The same script does two jobs:

- **`--mode template`** — generates a blank, tidy `.xlsx` for a growth or
  dose-response experiment (you paste your OD/growth readings into the empty
  `value` column).
- **`--mode plot`** *(default)* — reads a filled `.xlsx` and draws either a
  **growth curve** (value vs time) or a **dose-response curve** (value vs drug
  concentration, optionally log-scaled and normalized to the no-drug control).

| Growth curve (faceted by strain) | Dose-response (144 h, log-x, normalized) |
| --- | --- |
| ![growth curve demo](examples/growth_curve_demo.png) | ![dose-response demo](examples/dose_response_demo.png) |

---

## Requirements

- R (≥ 4.0) with the packages: `dplyr`, `ggplot2`, `openxlsx`.

```r
install.packages(c("dplyr", "ggplot2", "openxlsx"))
```

## Data schema (tidy / long format)

Every input file is one row per measurement, with these base columns:

| column | description |
| --- | --- |
| `name` | unique, human-readable sample id (not used as a key) |
| `group` | strain / treatment group (e.g. `OSU442`, `Are1`) |
| `pH` | pH of the condition (e.g. `5.5`, `ph7`) |
| `timepoint` | time of reading (h): `0, 24, 48, …` |
| `value` | the measurement (e.g. OD); **left blank in templates** |
| `rep` | replicate id |

Dose-response files add two columns:

| column | description |
| --- | --- |
| `drug_conc` | drug concentration (`0` for controls) |
| `treatment` | `test` (with drug) / `control` (no drug) |

The plotter only requires `name, group, pH, timepoint, value, rep`; the extra
columns are ignored in plain growth-curve mode, so a dose-response file also
works as a growth-curve file.

---

## Usage

### 1. Generate a template

```bash
# Dose-response template (defaults reproduce the BPS experiment)
Rscript RPlot_Growth_Curves.R --mode template --output my_experiment.xlsx

# Customize any dimension
Rscript RPlot_Growth_Curves.R --mode template \
  --groups OSU442,Are1,Are2 --ph 5.5,7 \
  --conc_start 600 --conc_factor 3 --conc_levels 8 \
  --timepoints 0,24,48,72,96,120,144 \
  --reps_test 3 --reps_control 4 \
  --output my_experiment.xlsx
```

The default concentration series is a 1:3 serial dilution
(`600 → 200 → 66.67 → 22.22 → 7.41 → 2.47 → 0.82 → 0.27`) plus `0` for controls.

Fill in the `value` column with your readings, then plot.

### 2. Plot a growth curve

```bash
Rscript RPlot_Growth_Curves.R \
  --input examples/growth_curve_demo.xlsx --sheet Growth_curve \
  --group_by pH,timepoint --facet_wrap group --facet_ncol 3 \
  --output growth_curve.png --title "Growth curve by pH"
```

### 3. Plot a dose-response curve

```bash
Rscript RPlot_Growth_Curves.R \
  --input examples/dose_response_demo.xlsx --sheet Dose_response \
  --group_by group,drug_conc \
  --filter_timepoint 144 --log_x --normalize_to_control \
  --output dose_response_144h.png --title "BPS dose-response (144 h)"
```

A dose-response curve is just `--group_by group,drug_conc` plus:

| option | effect |
| --- | --- |
| `--filter_timepoint <h>` | keep only one timepoint (e.g. the `144` endpoint) |
| `--log_x` | log10 x-axis over the concentration series (drops `conc = 0`) |
| `--normalize_to_control` | divide each value by the mean control (`treatment == control`, fallback `drug_conc == 0`) within group/pH/timepoint → *growth relative to control* |

Run `Rscript RPlot_Growth_Curves.R --help` for the full option list.

---

## Repository layout

```
growth-curve-tools/
├── RPlot_Growth_Curves.R          # the tool (template + plot modes)
├── templates/
│   ├── Dose_response_template.xlsx # blank dose-response design (BPS defaults)
│   └── Growth_curve_template.xlsx  # blank growth-curve design
├── examples/
│   ├── dose_response_demo.xlsx     # small filled demo (simulated data)
│   ├── dose_response_demo.png
│   ├── growth_curve_demo.xlsx      # small filled demo (simulated data)
│   └── growth_curve_demo.png
└── README.md
```

> The datasets under `examples/` contain **simulated** values for demonstration
> only — they are not experimental results.

---

## Author & lab

- **Thalison R Moreira** — <https://github.com/moreira-thalison>
- **LBM-UFG** (lab organization) — <https://github.com/LBM-UFG>

*Assisted by [Claude](https://www.anthropic.com) (Anthropic), via Claude Code.*
