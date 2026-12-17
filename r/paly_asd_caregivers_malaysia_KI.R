# =============================================================================
# Health and productivity burden of caregivers of children with autism spectrum disorder (adapted from the learning
# disability (LD) in Malaysia: PALY/QALY dynamic life-table model
#
# R implementation of workbook PALY_ASD_Caregivers_Malaysia_KI.xlsx. Absenteeism and presenteeism come from
# caregiving-attributable WPAI sources (items ask about the child's condition); the comparator productivity
# index n is applied to comparator and caregivers at both bounds: n = 1 at the upper bound (base case), and the
# population paid-work norm among employed people by sex and five-year age group (Baek et al. 2026, Table 3)
# at the lower bound. Reproduces the workbook's base case, both bounds, DSA, scenarios and PSA, plus tables and
# figures. The PSA uses the workbook's own 1,000 parameter draws (psa_draws.csv) so that its results match the
# workbook exactly; if that file is absent, R draws its own parameters (same distributions, different values).
#
# Outputs (written to ./outputs):
#   Tables  : table1_inputs.csv, table2_base_results.csv, table3_annual.csv,
#             table4_decomposition.csv, table5_per_parent.csv, table6_dsa.csv,
#             table7_scenarios.csv, table8_psa_summary.csv, table9_cross_validation.csv,
#             psa_iterations.csv
#             (+ all_tables.xlsx if the 'openxlsx' package is installed)
#   Figures : fig1_model_structure.png, fig2_ld_children.png,
#             fig3_annual_paly_qaly.png, fig4_annual_cost.png,
#             fig5_decomposition.png, fig6_tornado.png, fig7_scenarios.png,
#             fig8_psa_scatter.png, fig9_psa_histogram.png
#
# Packages: ggplot2, scales (required); openxlsx (optional).
# Run:      Rscript paly_asd_caregivers_malaysia_KI.R   (from the folder that holds this script)
# =============================================================================

suppressPackageStartupMessages({
  library(ggplot2)
  library(scales)
})

out_dir <- "outputs"
dir.create(out_dir, showWarnings = FALSE)

# -----------------------------------------------------------------------------
# 1. Source data (hardcoded from official statistics; see the workbook 'Data' sheet)
# -----------------------------------------------------------------------------
DATA <- list(
  # DOSM 2025 population ('000) by 5-year group: 0-4, 5-9, 10-14, 15-19
  # [PWD Statistics Malaysia 2025, Table 1.2]
  pop2025 = list(M = c(1169.6, 1295.0, 1350.5, 1415.4),
                 F = c(1092.4, 1241.4, 1258.3, 1289.3)),
  # JKM autism registrations 2025, bands <6, 6-12, 13-18
  # [PWD Statistics 2025, Tables 1.5-1.6]; female = total - male
  # AUTISM: JKM registered autism, all ages, Dec 2025 = 83,585. JKM publishes age and sex only for the
  # learning-disability category that contains autism (Statistical Report 2025, Table 9.6, Active:
  # 326,387 all ages; 186,843 aged 0-18), so autism is distributed on that structure (x 83,585 / 326,387).
  aut_total = 83585, ldcat_total = 326387,
  ld2025 = list(M = c(12264, 73791, 50155) * 83585 / 326387,
                F = (c(17339, 99883, 69621) - c(12264, 73791, 50155)) * 83585 / 326387),
  # Shair et al. 2024 (MOE school census 2022): prevalence per 1,000 at ages 0..18
  shair = c(rep(0, 5), 5.95, 5.95, rep(13.13, 6), rep(5.01, 6)),
  ld2023_total = 7856 + 66906 + 59716,
  # Registered adults with LD 2025 (lifelong scenario): 19-21, 22-35, 36-45, 46-59
  ld_adult = list(M = c(18054, 51099, 10824, 6751) * 83585 / 326387,
                  F = (c(25774, 77069, 19275, 12584) - c(18054, 51099, 10824, 6751)) * 83585 / 326387),
  adult_lo = c(19, 22, 36, 46), adult_hi = c(21, 35, 45, 59),
  # DOSM abridged life table 2025e (Table 2.3)
  lt_ages = c(0, 1, 5, 10, 15, 20, 25, 30, 35, 40, 45, 50, 55, 60, 65, 70, 75, 80),
  lx = list(M = c(100000, 99280, 99153, 99061, 98909, 98480, 98041, 97558, 96890, 95890,
                  94424, 92041, 88433, 82850, 75719, 66482, 55190, 41157),
            F = c(100000, 99377, 99262, 99192, 99087, 98936, 98745, 98488, 98127, 97600,
                  96789, 95451, 93363, 90063, 85386, 78816, 69437, 56382)),
  m80 = list(M = 0.1588, F = 0.13795),
  L0 = list(M = 99325, F = 99419),
  # DOSM LFS 2025, four quarters; bands 15-24, 25-34, 35-44, 45-54, 55-64 (%)
  lfpr = list(
    M = rbind(c(52.0, 96.0, 97.0, 96.3, 76.7), c(55.2, 93.5, 97.6, 93.2, 78.4),
              c(53.8, 96.2, 96.8, 93.9, 76.4), c(53.2, 97.9, 98.3, 92.7, 72.7)),
    F = rbind(c(43.6, 74.3, 70.8, 54.6, 24.5), c(40.0, 77.6, 68.4, 59.4, 23.5),
              c(41.2, 73.9, 68.7, 61.3, 25.2), c(42.6, 72.3, 66.6, 62.8, 28.1))),
  ur = rbind(c(9.8, 2.3, 0.9, 1.3, 3.5), c(9.9, 2.4, 0.8, 1.3, 2.4),
             c(9.9, 2.5, 0.8, 1.2, 1.9), c(9.8, 2.3, 1.0, 1.4, 1.4)),
  band_lo = c(0, 15, 25, 35, 45, 55, 65),
  # Malaysian EQ-5D-5L norms by age [Vasan Thakumar et al. 2026]
  util_lo = c(0, 25, 35, 45, 55, 65),
  util = c(0.938, 0.935, 0.914, 0.927, 0.901, 0.868),
  # Births by mother's age group, Q4 2024 [DOSM Demographic Statistics]
  mab_births = c(2435, 45828, 52124, 4640),
  mab_age = c(18, 25, 35, 42),
  births2025 = 396175, male_birth_share = 0.516
)
DATA$mab_share <- DATA$mab_births / sum(DATA$mab_births)

# Employment ratio by band = mean LFPR x (1 - mean UR); zero outside 15-64
ur_mean <- colMeans(DATA$ur) / 100
ER <- lapply(DATA$lfpr, function(m) c(0, colMeans(m) / 100 * (1 - ur_mean), 0))

# -----------------------------------------------------------------------------
# 2. Base-case parameters (workbook 'Inputs' sheet)
# -----------------------------------------------------------------------------
BASE <- list(
  p_emp_mothers = 166 / 297,   # Hamis et al. 2026: mothers of children with ASD employed
  L_mother_override = NA,      # set a value (e.g. 0.31) to override the derived reduction
  L_father = 0,                # relative reduction in fathers' LFP
  # employed-sample-weighted mean of WPAI sources whose items ask about the child's condition:
  # Yang 2022 NF1-PN WPAI:CG (n 56: 6.9%, 17.3%); Marshall 2026 JIA parents WPAI-SHP (n 611: 6%, 14%);
  # Shenoi 2018 SJIA WPAI:SHP (n 41: 10%, 11%)
  A = (56 * 0.069 + 611 * 0.06 + 41 * 0.10) / 708, P = (56 * 0.173 + 611 * 0.14 + 41 * 0.11) / 708,
  ap_attrib = "caregiving",    # "caregiving" = inputs already attributable (norm only sets baseline);
                               # "allcause" = own-health WPAI, excess over the norm attributed to caregiving
  primary_female = 0.747,      # Hamis 2026: main caregivers 74.7% female = P(mother is primary caregiver)
  sec_effect = 0.5,            # primary caregiver bears the full measured effect, the secondary
                               # caregiver this fraction of it (assumption; 0 = one effect per child, 1 = Sansom et al. 2023)
  mother_AP_factor = NA, father_AP_factor = NA,   # NA = primary/secondary allocation
  mother_U_factor = NA, father_U_factor = NA,
  additive_PI = FALSE,         # TRUE = Das 2026 additive index (1 - A - P)
  mild_share = 0, mild_A = 0.06, mild_P = 0.12, mild_L_factor = 0.5,  # milder-condition mix
  valuation = "gdp",           # "gdp" = value added per employment; "fte" = per hour x FTE hours; "wage" = median wage
  prices = "current",          # "current" = 2025 current prices (x deflator); "constant" = 2015 prices (scenario)
  comp_norm = NULL,            # NULL = n = 1 (upper bound); list(F = ..., M = ...) of 12 age-band values = lower bound (NORM_AGE);
                               # a named vector c(F = , M = ) applies one value at all ages
  wage_monthly = 2940, wage_year = 2024, wage_uprate = 0.015,
  util_ratio = 0.77 / 0.92,    # Arora et al. 2020: ASD subgroup EQ-5D-5L 0.77 (95% CI 0.74-0.79) vs norm 0.92
  va_emp = 102672,             # RM/person, value added per employment, 2025, constant 2015 prices (DOSM Labour Productivity 2025)
  va_hour = 44.5,              # RM/hour, 2025, constant 2015 prices (DOSM); FTE scenario
  fte_hours = 2340,            # 45 h/week x 52 weeks (Employment Act 1955 as amended 2022)
  deflator2025 = 2025.4 / 1737.0,  # implicit GDP deflator 2025 (current / constant GDP): rebases to current prices
  infl2026 = 0.015,            # context only
  va_growth = 0,
  disc = 0.03, horizon = 30,
  mab_shift = 0, father_gap = 3, ppc = 2,
  births_growth = 0, reg_g0 = 0, reg_taper = 10,
  lifelong = FALSE, cohort_scale = 1, prev_based = FALSE,
  # Household structure: scenario only; base keeps one mother + one father per child
  hh_based = FALSE,
  children_per_hh = 1.10,   # registered autistic children per affected household
  sp_share = 0.07,          # share of affected households headed by a single parent
  sp_mother_share = 0.90    # of single-parent households, share headed by the mother
)

# -----------------------------------------------------------------------------
# 3. Model functions
# -----------------------------------------------------------------------------
# Survivors lx at (possibly fractional) age x: geometric interpolation within
# bands; constant m(80+) beyond 80
lx_at <- function(x, s) {
  a <- DATA$lt_ages; l <- DATA$lx[[s]]
  out <- numeric(length(x))
  hi <- x >= 80
  out[hi] <- l[length(l)] * exp(-DATA$m80[[s]] * (x[hi] - 80))
  if (any(!hi)) {
    i <- findInterval(x[!hi], a)
    out[!hi] <- l[i] * (l[i + 1] / l[i])^((x[!hi] - a[i]) / (a[i + 1] - a[i]))
  }
  out
}
band_of <- function(x, lo) findInterval(x, lo)   # 1-based index of the band

run_model <- function(p = list(), detail = FALSE) {
  p <- modifyList(BASE, p)
  L_m <- if (is.na(p$L_mother_override)) 1 - p$p_emp_mothers / ER$F[4] else p$L_mother_override
  Lsex <- c(F = L_m, M = p$L_father)
  pf <- p$primary_female
  wF <- pf + (1 - pf) * p$sec_effect; wM <- (1 - pf) + pf * p$sec_effect
  APf <- c(F = ifelse(is.na(p$mother_AP_factor), wF, p$mother_AP_factor),
           M = ifelse(is.na(p$father_AP_factor), wM, p$father_AP_factor))
  UFf <- c(F = ifelse(is.na(p$mother_U_factor), wF, p$mother_U_factor),
           M = ifelse(is.na(p$father_U_factor), wM, p$father_U_factor))
  CN <- if (is.null(p$comp_norm)) c(F = 1, M = 1) else p$comp_norm
  pmult <- function(L, A, P) if (p$additive_PI) (1 - L) * (1 - A - P) else (1 - L) * (1 - A) * (1 - P)
  years <- 2025:2055; nT <- length(years)
  maxage <- if (p$lifelong) 59 else 18

  # --- child population, ages 0-18, by sex (cohort ageing)
  P <- list()
  for (s in c("M", "F")) {
    m <- matrix(0, 19, nT)
    m[, 1] <- DATA$pop2025[[s]][(0:18) %/% 5 + 1] * 1000 / 5
    share <- if (s == "M") DATA$male_birth_share else 1 - DATA$male_birth_share
    px <- lx_at(1:18, s) / lx_at(0:17, s)
    for (t in 2:nT) {
      births <- DATA$births2025 * (1 + p$births_growth)^(years[t] - 2025)
      m[1, t] <- births * share * DATA$L0[[s]] / 1e5
      m[2:19, t] <- m[1:18, t - 1] * px
    }
    P[[s]] <- m
  }
  # --- registration rates (2025 calibration) and multiplier
  band_rows <- list(1:6, 7:13, 14:19)
  rate <- lapply(c(M = "M", F = "F"), function(s)
    sapply(1:3, function(b) DATA$ld2025[[s]][b] / sum(P[[s]][band_rows[[b]], 1])))
  regmult <- numeric(nT); regmult[1] <- 1
  for (t in 2:nT) regmult[t] <- regmult[t - 1] *
    (1 + p$reg_g0 * max(0, 1 - (years[t] - 2026) / p$reg_taper))
  age_band <- c(rep(1, 6), rep(2, 7), rep(3, 6))
  N <- list()
  for (s in c("M", "F")) {
    n <- matrix(0, maxage + 1, nT)
    n[1:19, ] <- if (p$prev_based) sweep(P[[s]] * DATA$shair / 1000, 2, regmult, `*`) else
      sweep(P[[s]] * rate[[s]][age_band], 2, regmult, `*`) * p$cohort_scale
    if (p$lifelong) {
      for (b in 1:4) {
        ages <- DATA$adult_lo[b]:DATA$adult_hi[b]
        n[ages + 1, 1] <- DATA$ld_adult[[s]][b] / length(ages) * p$cohort_scale
      }
      pxa <- lx_at(19:maxage, s) / lx_at(18:(maxage - 1), s)
      for (t in 2:nT) n[20:(maxage + 1), t] <- n[19:maxage, t - 1] * pxa
    }
    N[[s]] <- n
  }
  Ntot <- N$M + N$F

  # --- parent groups: parent sex x child age x maternal age group
  grid <- expand.grid(k = 1:4, a = 0:maxage, ps = c("F", "M"), grp = c("couple", "lone"), stringsAsFactors = FALSE)
  # count of this parent type per registered child
  if (!p$hh_based) {
    grid$cm <- ifelse(grid$grp == "couple", p$ppc / 2, 0)
  } else {
    grid$cm <- ifelse(grid$grp == "couple", (1 - p$sp_share) / p$children_per_hh,
                      p$sp_share * ifelse(grid$ps == "F", p$sp_mother_share, 1 - p$sp_mother_share) / p$children_per_hh)
  }
  grid <- grid[grid$cm > 0, ]
  grid$share <- DATA$mab_share[grid$k]
  grid$ab <- DATA$mab_age[grid$k] + p$mab_shift + ifelse(grid$ps == "M", p$father_gap, 0)
  grid$age <- grid$ab + grid$a
  grid$surv <- ifelse(grid$ps == "F", lx_at(grid$age, "F") / lx_at(grid$ab, "F"),
                      lx_at(grid$age, "M") / lx_at(grid$ab, "M"))
  grid$er <- ifelse(grid$ps == "F", ER$F[band_of(grid$age, DATA$band_lo)],
                    ER$M[band_of(grid$age, DATA$band_lo)])
  grid$u <- DATA$util[band_of(grid$age, DATA$util_lo)]
  grid$L <- Lsex[grid$ps]
  # a lone parent carries the full measured effect, not a share of it
  grid$f <- ifelse(grid$grp == "couple", APf[grid$ps], 1)
  grid$uf <- ifelse(grid$grp == "couple", UFf[grid$ps], 1)
  ms <- p$mild_share; Lm <- grid$L * p$mild_L_factor
  grid$n <- if (is.list(CN)) {
    bi <- pmax(findInterval(grid$age, seq(15, 70, 5)), 1)   # 15-19, ..., 65-69, 70+
    ifelse(grid$ps == "F", CN$F[bi], CN$M[bi])
  } else unname(CN[grid$ps])
  # index of an employed caregiver relative to the comparator
  emp_idx <- function(A, P) {
    if (is.null(p$comp_norm) || p$ap_attrib == "caregiving") return(pmult(0, A * grid$f, P * grid$f))
    meas <- pmult(0, A, P)   # measured WPAI = total impairment; excess over norm is caregiving-attributable
    (grid$n - grid$f * pmax(grid$n - meas, 0)) / grid$n
  }
  e_b <- emp_idx(p$A, p$P); e_m <- emp_idx(p$mild_A, p$mild_P)
  grid$mult <- (1 - ms) * (1 - grid$L) * e_b + ms * (1 - Lm) * e_m
  # decomposition weights (exit, absenteeism, presenteeism), mixed over severity
  cg <- is.null(p$comp_norm) || p$ap_attrib == "caregiving"
  ab_b <- if (cg) p$A * grid$f else (1 - e_b) * p$A / (p$A + p$P)
  ab_m <- if (cg) p$mild_A * grid$f else (1 - e_m) * p$mild_A / (p$mild_A + p$mild_P)
  grid$ch_exit <- (1 - ms) * grid$L + ms * Lm
  grid$ch_abs  <- (1 - ms) * (1 - grid$L) * ab_b + ms * (1 - Lm) * ab_m
  grid$ch_pres <- (1 - ms) * (1 - grid$L) * (1 - e_b - ab_b) + ms * (1 - Lm) * (1 - e_m - ab_m)

  Ty <- years[years >= 2026 & years <= 2025 + p$horizon]
  ti <- match(Ty, years)
  cnt <- Ntot[grid$a + 1, ti, drop = FALSE] * grid$share * grid$surv * grid$cm  # groups x years
  isF <- grid$ps == "F"
  colw <- function(w, sel = TRUE) colSums(cnt[sel, , drop = FALSE] * w[sel])
  ann <- data.frame(
    year = Ty,
    mothers = colSums(cnt[isF, , drop = FALSE]), fathers = colSums(cnt[!isF, , drop = FALSE]),
    paly_comp_F = colw(grid$er * grid$n, isF), paly_comp_M = colw(grid$er * grid$n, !isF),
    paly_car_F = colw(grid$er * grid$mult * grid$n, isF), paly_car_M = colw(grid$er * grid$mult * grid$n, !isF),
    emp_comp_F = colw(grid$er, isF), emp_comp_M = colw(grid$er, !isF),
    emp_car_F = colw(grid$er * (1 - grid$L), isF), emp_car_M = colw(grid$er * (1 - grid$L), !isF),
    qaly_comp = colw(grid$u),
    exit = colw(grid$er * grid$ch_exit * grid$n),
    abs = colw(grid$er * grid$ch_abs * grid$n),
    pres = colw(grid$er * grid$ch_pres * grid$n),
    qaly_car = colw(grid$u * (1 - (1 - p$util_ratio) * grid$uf))
  )
  ann$parents <- ann$mothers + ann$fathers
  ann$paly_lost_F <- ann$paly_comp_F - ann$paly_car_F
  ann$paly_lost_M <- ann$paly_comp_M - ann$paly_car_M
  ann$paly_lost <- ann$paly_lost_F + ann$paly_lost_M
  ann$qaly_lost <- ann$qaly_comp - ann$qaly_car
  ann$df <- 1 / (1 + p$disc)^(ann$year - 2026)
  dfl <- if (p$prices == "current") p$deflator2025 else 1
  va <- switch(p$valuation,
    wage = p$wage_monthly * 12 * (if (p$prices == "current") 1 else 1 / p$deflator2025),
    fte  = p$va_hour * p$fte_hours * dfl,   # GDP per equivalent full-time worker
    p$va_emp * dfl)                          # DOSM value added per employment 2025, rebased to current prices
  ann$va_fte <- va * (1 + p$va_growth)^(ann$year - 2026)
  ann$cost <- ann$paly_lost * ann$va_fte
  ann$ld_children <- colSums(Ntot[1:19, ti, drop = FALSE])

  res <- list(
    L_mother = L_m, va_fte = va,
    paly_lost_undisc = sum(ann$paly_lost), paly_lost_disc = sum(ann$paly_lost * ann$df),
    paly_lost_F_undisc = sum(ann$paly_lost_F), paly_lost_M_undisc = sum(ann$paly_lost_M),
    paly_lost_F_disc = sum(ann$paly_lost_F * ann$df), paly_lost_M_disc = sum(ann$paly_lost_M * ann$df),
    qaly_lost_undisc = sum(ann$qaly_lost), qaly_lost_disc = sum(ann$qaly_lost * ann$df),
    cost_undisc = sum(ann$cost), cost_disc = sum(ann$cost * ann$df),
    parent_years = sum(ann$parents),
    exit_disc = sum(ann$exit * ann$df), abs_disc = sum(ann$abs * ann$df), pres_disc = sum(ann$pres * ann$df),
    ld_2025 = sum(Ntot[1:19, 1])
  )
  res$paly_per_parent_year <- res$paly_lost_undisc / res$parent_years
  res$pct_lost_F <- sum(ann$paly_lost_F) / sum(ann$paly_comp_F)
  res$pct_lost_M <- sum(ann$paly_lost_M) / sum(ann$paly_comp_M)
  res$pct_lost_all <- sum(ann$paly_lost) / sum(ann$paly_comp_F + ann$paly_comp_M)
  res$qaly_paly_ratio <- res$qaly_lost_disc / res$paly_lost_disc
  # Productivity index (Ademi et al. 2021); comparator index = 1.
  # pi_emp_*: employed parents, absenteeism and presenteeism only. pi_*: incl. labour force exit, population-weighted.
  res$parents_per_child <- sum(grid$cm[grid$a == 0 & grid$k == 1])
  res$pi_emp_F <- (1 - p$A * APf[["F"]]) * (1 - p$P * APf[["F"]])
  res$pi_emp_M <- (1 - p$A * APf[["M"]]) * (1 - p$P * APf[["M"]])
  # employment reported separately from the productivity index
  res$emp_rel_F <- sum(ann$emp_car_F) / sum(ann$emp_comp_F); res$emp_rel_M <- sum(ann$emp_car_M) / sum(ann$emp_comp_M)
  res$pi_F <- 1 - res$pct_lost_F; res$pi_M <- 1 - res$pct_lost_M; res$pi_overall <- 1 - res$pct_lost_all
  if (detail) {
    # illustrative per-parent loss over a full caregiving period (child 0-18, undiscounted)
    g18 <- grid[grid$a <= 18 & grid$grp == "couple", ]
    per_parent <- sapply(c(Mother = "F", Father = "M"), function(s) {
      g <- g18[g18$ps == s, ]
      c(paly = sum(g$share * g$surv * g$er * g$n * (1 - g$mult)),
        qaly = sum(g$share * g$surv * g$u * g$uf) * (1 - p$util_ratio))
    })
    res$annual <- ann; res$per_parent <- per_parent; res$rate <- rate
  }
  res
}

# -----------------------------------------------------------------------------
# 4. Base case
# -----------------------------------------------------------------------------
base <- run_model(detail = TRUE)

# Verification against the Excel workbook / Python engine (base case, discounted)
# Baek et al. 2026 (Soc Sci Med 411:118847), Table 3: paid-work index among employed people, 15-19 ... 70+
NORM_AGE <- list(F = c(0.827, 0.818, 0.811, 0.813, 0.813, 0.812, 0.814, 0.813, 0.814, 0.813, 0.810, 0.818),
                 M = c(0.856, 0.850, 0.845, 0.845, 0.846, 0.848, 0.845, 0.846, 0.847, 0.845, 0.851, 0.853))
NORM_ALL <- c(F = 0.815, M = 0.847)   # all ages (scenario)
NORM <- NORM_AGE
LB <- list(comp_norm = NORM)
lower <- run_model(LB, detail = TRUE)
expected <- c(paly_lost_disc = 256729.512934468, qaly_lost_disc = 178862.944431122,
              cost_disc = 30735395504.2236, paly_lost_undisc = 372985.310663612)
expected_lb <- c(paly_lost_disc = 211688.355628698, cost_disc = 25343114079.5549, paly_lost_undisc = 307547.015192417)
chk <- sapply(names(expected), function(k) base[[k]] / expected[[k]] - 1)
chk_lb <- sapply(names(expected_lb), function(k) lower[[k]] / expected_lb[[k]] - 1)
cat("Reconciliation with workbook, upper bound (relative difference):\n"); print(signif(chk, 3))
cat("Reconciliation with workbook, lower bound (relative difference):\n"); print(signif(chk_lb, 3))
stopifnot(abs(base$ld_2025 - 83585 * 186843 / 326387) < 1e-6, all(abs(chk) < 1e-8), all(abs(chk_lb) < 1e-8))

fmt <- function(x, d = 0) formatC(x, format = "f", digits = d, big.mark = ",")

# Table 1: key inputs
table1 <- data.frame(
  Parameter = c("Registered autistic children aged 0-18, 2025 (derived)", "Live births 2025 (held constant)",
                "Mother's mean age at birth (y)", "Father's age gap (y)",
                "Employment ratio, women 35-44", "Reduction in mothers' LFP",
                "Reduction in fathers' LFP", "Absenteeism (caregiving)", "Presenteeism (caregiving)",
                "Mothers' share of primary caregivers", "Secondary caregiver's effect (fraction of primary)",
                "Caregiver utility ratio", "VA per employment, 2025 (RM, constant 2015 prices)",
                "VA per hour, 2025 (RM, constant 2015 prices; FTE scenario)", "Implicit GDP deflator 2025", "Price change 2025-2026 (context)",
                "Value of one PALY (2025 current prices)", "Discount rate", "Time horizon (y)"),
  Base = c(fmt(base$ld_2025), fmt(DATA$births2025), fmt(sum(DATA$mab_share * DATA$mab_age), 1),
           BASE$father_gap, percent(ER$F[4], 0.1), percent(base$L_mother, 0.1),
           percent(BASE$L_father, 0.1), percent(BASE$A, 0.1), percent(BASE$P, 0.1),
           percent(BASE$primary_female, 0.1), BASE$sec_effect, round(BASE$util_ratio, 3),
           fmt(BASE$va_emp), BASE$va_hour, round(BASE$deflator2025, 3), percent(BASE$infl2026, 0.1),
           fmt(base$va_fte), percent(BASE$disc, 0.1), BASE$horizon),
  Range = c("-", "scenario -2%/y", "28.3-31.5", "2-5", "-", "5%-31%", "0-5%", "7-18%", "11-58%", "69.8-79.6%", "0-1",
            "0.80-0.86", "+/-10%", "x 2,340 h", "-", "0-3%", "derived", "0-5%", "10, 20"),
  Source = c("JKM via DOSM PWD Statistics 2025", "DOSM Vital Statistics 2026", "DOSM Demographic Statistics",
             "Assumption", "DOSM LFS 2025", "Hamis et al. 2026", "Hamis 2026; Cidav 2012",
             "Pooled caregiver WPAI; Sansom et al. 2023", "Pooled caregiver WPAI; Sansom et al. 2023", "Hamis et al. 2026", "Assumption",
             "Arora et al. 2020", "DOSM Labour Productivity Q2 2026", "DOSM Labour Productivity Q2 2026",
             "DOSM GDP 2025 (current / constant)", "Assumption", "Calculated", "MOH Pharmacoeconomic Guideline 2019", "Assumption"))

# Table 2: base-case results
table2 <- data.frame(
  Outcome = c("PALYs lost, total", "  mothers", "  fathers", "QALYs lost", "Cost of PALYs lost (RM bn)",
              "Average annual cost (RM bn)", "PALYs lost per parent-year", "QALYs lost per parent-year",
              "Cost per parent-year (RM)", "Productivity index - employed mothers (A and P only)",
              "Productivity index - employed fathers (A and P only)", "Productivity index - mothers (incl. exit)",
              "Productivity index - fathers (incl. exit)", "Productivity index - all parents"),
  Undiscounted = c(fmt(base$paly_lost_undisc), fmt(base$paly_lost_F_undisc), fmt(base$paly_lost_M_undisc),
                   fmt(base$qaly_lost_undisc), fmt(base$cost_undisc / 1e9, 1), fmt(base$cost_undisc / 1e9 / 30, 2),
                   fmt(base$paly_per_parent_year, 3), fmt(base$qaly_lost_undisc / base$parent_years, 3),
                   fmt(base$cost_undisc / base$parent_years), round(base$pi_emp_F, 3), round(base$pi_emp_M, 3),
                   round(base$pi_F, 3), round(base$pi_M, 3), round(base$pi_overall, 3)),
  Discounted = c(fmt(base$paly_lost_disc), fmt(base$paly_lost_F_disc), fmt(base$paly_lost_M_disc),
                 fmt(base$qaly_lost_disc), fmt(base$cost_disc / 1e9, 1), fmt(base$cost_disc / 1e9 / 30, 2),
                 "-", "-", "-", "-", "-", "-", "-", "-"))

# Table 3: annual results
a <- base$annual
table3 <- data.frame(Year = a$year, LD_children = round(a$ld_children), Parents = round(a$parents),
                     PALY_comparator = round(a$paly_comp_F + a$paly_comp_M),
                     PALY_lost = round(a$paly_lost), QALY_lost = round(a$qaly_lost),
                     Cost_RM_million = round(a$cost / 1e6, 1),
                     Cost_RM_million_disc = round(a$cost * a$df / 1e6, 1))

# Table 4: decomposition of discounted PALY loss
dec <- c(`Leaving the labour force` = base$exit_disc, Absenteeism = base$abs_disc, Presenteeism = base$pres_disc)
table4 <- data.frame(Channel = names(dec), PALYs_lost = round(dec), Share = percent(dec / sum(dec), 0.1))

# Table 5: illustrative per-parent loss (child 0-18, registered from birth, undiscounted)
pp <- base$per_parent
table5 <- data.frame(Parent = colnames(pp), PALYs_lost = round(pp["paly", ], 2),
                     Value_RM = fmt(pp["paly", ] * base$va_fte), QALYs_lost = round(pp["qaly", ], 2))

# -----------------------------------------------------------------------------
# 5. Deterministic sensitivity analysis
# -----------------------------------------------------------------------------
p0 <- 166 / 297; se <- sqrt(p0 * (1 - p0) / 297)
dsa_def <- list(
  list("Presenteeism (7-21%)", list(P = 0.07), list(P = 0.21)),
  list("Absenteeism (3-10%)", list(A = 0.03), list(A = 0.10)),
  list("Secondary caregiver's share of the effect (0-1)", list(sec_effect = 0), list(sec_effect = 1)),
  list("Mothers' labour force participation reduction (5-31%)", list(L_mother_override = 0.05), list(L_mother_override = 0.31)),
  list("Fathers' labour force participation reduction (0-5%)", list(L_father = 0), list(L_father = 0.05)),
  list("Caregiver utility ratio (0.86-0.80)", list(util_ratio = 0.79 / 0.92), list(util_ratio = 0.74 / 0.92)),
  list("Value of a PALY (+/-10%)", list(va_emp = 102672 * 0.9), list(va_emp = 102672 * 1.1)),
  list("Mothers' mean age at birth (28.3-31.5 y)", list(mab_shift = -2.2), list(mab_shift = 1.0)),
  list("Fathers' age gap (2-5 y)", list(father_gap = 2), list(father_gap = 5)),
  list("Mothers' share of primary caregiving (69.8-79.6%)", list(primary_female = 0.698), list(primary_female = 0.796)),
  list("Discount rate (5%-0%)", list(disc = 0.05), list(disc = 0)),
  list("Registered autistic children 0-18 (47,431-53,353)", list(cohort_scale = 47431 / 47848.94), list(cohort_scale = 53353 / 47848.94)))
table6 <- do.call(rbind, lapply(dsa_def, function(d) {
  lo <- run_model(d[[2]]); hi <- run_model(d[[3]])
  data.frame(Parameter = d[[1]],
             PALY_low = lo$paly_lost_disc, PALY_high = hi$paly_lost_disc,
             QALY_low = lo$qaly_lost_disc, QALY_high = hi$qaly_lost_disc,
             Cost_low_bn = lo$cost_disc / 1e9, Cost_high_bn = hi$cost_disc / 1e9)
}))
table6 <- table6[order(-abs(table6$Cost_high_bn - table6$Cost_low_bn)), ]

# -----------------------------------------------------------------------------
# 6. Scenario analyses
# -----------------------------------------------------------------------------
A0 <- BASE$A; P0 <- BASE$P
Lw <- 1 - p0 / (sum(base$annual$emp_comp_F) / sum(base$annual$mothers))   # L referenced to modelled mothers' age mix
scen_def <- list(
  "Base case (upper bound: comparator productivity index 1)" = list(),
  "Lower bound: comparator at age-specific population paid-work norms (women 0.810-0.827, men 0.845-0.856)" = LB,
  "Independent route: own-health caregiver WPAI (10.8%, 29.4%) minus population norms" = list(A = 0.108, P = 0.294, comp_norm = NORM, ap_attrib = "allcause"),
  "Inputs from WPAI:CG only (6.9%, 17.3%)" = list(A = 0.069, P = 0.173),
  "Inputs pooled by simple mean (7.6%, 14.1%)" = list(A = 0.0763, P = 0.141),
  "Inputs excluding systemic JIA" = list(A = (56 * 6.9 + 611 * 6) / 667 / 100, P = (56 * 17.3 + 611 * 14) / 667 / 100),
  "Chronic-disease caregiver meta-analysis, mixed instruments (14%, 32%)" = list(A = 0.14, P = 0.32),
  "Lower bound, all-ages norms (women 0.815, men 0.847)" = list(comp_norm = NORM_ALL),
  "Lower bound with Finnish weighted norms (women 0.76, men 0.78)" = list(comp_norm = c(F = 0.76, M = 0.78)),
  "Lower bound with baseline productivity 0.95 (Canadian presenteeism norm)" = list(comp_norm = c(F = 0.951, M = 0.951)),
  "Secondary caregiver bears no effect (s = 0)" = list(sec_effect = 0),
  "Both parents bear the full effect (s = 1)" = list(sec_effect = 1),
  "Household unit of analysis (1.10 children/household, 7% single-parent)" = list(hh_based = TRUE),
  "Household unit of analysis (1.05 children/household, 3% single-parent)" = list(hh_based = TRUE, children_per_hh = 1.05, sp_share = 0.03),
  "Household unit of analysis (1.20 children/household, 13% single-parent)" = list(hh_based = TRUE, children_per_hh = 1.20, sp_share = 0.13),
  "Lifelong caregiving (registered autistic adults 19-59 included)" = list(lifelong = TRUE),
  "10-year horizon (2026-2035)" = list(horizon = 10),
  "20-year horizon (2026-2045)" = list(horizon = 20),
  "Registration grows 23.5% a year, tapering to 0 by 2031" = list(reg_g0 = 0.235, reg_taper = 5),
  "Prevalence-based denominator (school census)" = list(prev_based = TRUE),
  "Mothers' LFP reduction 31%" = list(L_mother_override = 0.31),
  "Mothers' LFP reduction referenced to modelled mothers' age mix" = list(L_mother_override = Lw),
  "Additive productivity index" = list(additive_PI = TRUE),
  "Utility ratio for all intellectual-disability caregivers (0.87)" = list(util_ratio = 0.80 / 0.92),
  "25% of children with lower support needs (inputs x 0.6)" = list(mild_share = 0.25, mild_A = 0.6 * A0, mild_P = 0.6 * P0),
  "50% of children with lower support needs (inputs x 0.6)" = list(mild_share = 0.50, mild_A = 0.6 * A0, mild_P = 0.6 * P0),
  "Wage-based valuation (median RM2,940/month)" = list(valuation = "wage"),
  "Constant 2015 prices" = list(prices = "constant"),
  "Live births fall 2% a year" = list(births_growth = -0.02),
  "Real productivity growth 2% a year" = list(va_growth = 0.02),
  "Discount rate 0%" = list(disc = 0),
  "Discount rate 5%" = list(disc = 0.05),
  "Sansom et al. 2023 basis (n = 1, s = 1, 10 years, 5%)" = list(sec_effect = 1, horizon = 10, disc = 0.05))
table7 <- do.call(rbind, lapply(names(scen_def), function(n) {
  r <- run_model(scen_def[[n]])
  data.frame(Scenario = n, PALY_lost_disc = r$paly_lost_disc, QALY_lost_disc = r$qaly_lost_disc,
             Cost_bn_disc = r$cost_disc / 1e9, PALY_lost_undisc = r$paly_lost_undisc,
             Parent_years = r$parent_years, Pct_lost_mothers = r$pct_lost_F,
             Pct_lost_fathers = r$pct_lost_M, PALY_per_parent_year = r$paly_per_parent_year)
}))
table7$Cost_vs_base <- percent(table7$Cost_bn_disc / table7$Cost_bn_disc[1] - 1, 0.1)   # unrounded values; round when reporting

# -----------------------------------------------------------------------------
# 7. Probabilistic sensitivity analysis (1,000 iterations)
#    Uses the workbook's parameter draws (psa_draws.csv) when present, so the PSA
#    matches the workbook's PSA sheet exactly. Otherwise R draws its own values from
#    the same distributions (results then differ slightly because the random streams differ).
# -----------------------------------------------------------------------------
set.seed(20261112)
beta_ms <- function(m, s) { k <- m * (1 - m) / s^2 - 1; c(m * k, (1 - m) * k) }
bA <- beta_ms(BASE$A, (0.10 - 0.03) / 3.92); bP <- beta_ms(BASE$P, (0.21 - 0.07) / 3.92)
bU <- beta_ms(0.77 / 0.92, (0.79 - 0.74) / 0.92 / 3.92)
gk <- (1.96 / 0.1)^2; gth <- 102672 / gk
bL <- beta_ms(0.178, (0.31 - 0.05) / 3.92)   # mothers' LFP reduction: 5-31% as 95% interval
n_iter <- 1000
draws <- data.frame(
  L_mother_override = rbeta(n_iter, bL[1], bL[2]), primary_female = rbeta(n_iter, 222, 75), L_father = runif(n_iter, 0, 0.05),
  A = rbeta(n_iter, bA[1], bA[2]), P = rbeta(n_iter, bP[1], bP[2]),
  util_ratio = rbeta(n_iter, bU[1], bU[2]), va_emp = rgamma(n_iter, shape = gk, scale = gth),
  mab_shift = runif(n_iter, -2.2, 1.0), father_gap = runif(n_iter, 2, 5),
  cohort_scale = runif(n_iter, 47431 / 47848.94, 53353 / 47848.94),
  sec_effect = rbeta(n_iter, 2, 2))   # Beta(2,2); Uniform(0,1) as sensitivity
draws_file <- "psa_draws.csv"
use_wb_draws <- file.exists(draws_file)
if (use_wb_draws) {
  draws <- read.csv(draws_file)[, names(draws)]
  stopifnot(nrow(draws) == n_iter)
}
psa_run <- function(extra) t(sapply(seq_len(n_iter), function(i) {
  r <- run_model(modifyList(as.list(draws[i, ]), extra))
  c(paly_lost_disc = r$paly_lost_disc, qaly_lost_disc = r$qaly_lost_disc,
    cost_disc = r$cost_disc, paly_lost_undisc = r$paly_lost_undisc)
}))
psa <- psa_run(list()); psa_lb <- psa_run(LB)
colnames(psa_lb) <- paste0("LB_", colnames(psa_lb))
psa_iter <- cbind(iteration = seq_len(n_iter), draws, psa, psa_lb)
summ <- function(m, b) data.frame(Base = b, Mean = colMeans(m), P2.5 = apply(m, 2, quantile, 0.025), P97.5 = apply(m, 2, quantile, 0.975))
table8 <- rbind(
  cbind(Outcome = c("Upper bound: PALYs lost (disc.)", "QALYs lost (disc.)", "Upper bound: value RM bn (disc.)", "Upper bound: PALYs lost (undisc.)"),
        summ(psa, c(base$paly_lost_disc, base$qaly_lost_disc, base$cost_disc, base$paly_lost_undisc)) / c(1, 1, 1e9, 1)),
  cbind(Outcome = c("Lower bound: PALYs lost (disc.)", "QALYs lost (disc.)", "Lower bound: value RM bn (disc.)", "Lower bound: PALYs lost (undisc.)"),
        summ(psa_lb, c(lower$paly_lost_disc, lower$qaly_lost_disc, lower$cost_disc, lower$paly_lost_undisc)) / c(1, 1, 1e9, 1)))
rownames(table8) <- NULL
table8$Base_in_interval <- with(table8, Base >= P2.5 & Base <= P97.5)
if (use_wb_draws) {   # PSA summary must equal the workbook's PSA sheet (rows 4-10)
  expected_psa <- c(ub_mean = 291013.983024887, ub_lo = 198895.588959397, ub_hi = 409735.361104311,
                    lb_mean = 240312.475663451, lb_lo = 163797.831227908, lb_hi = 339057.385760683)
  got_psa <- c(table8$Mean[1], table8$P2.5[1], table8$P97.5[1], table8$Mean[5], table8$P2.5[5], table8$P97.5[5])
  cat("Reconciliation with workbook, PSA (relative difference):\n"); print(signif(got_psa / expected_psa - 1, 3))
  stopifnot(all(abs(got_psa / expected_psa - 1) < 1e-8))
}

# Table 9: cross-validation against published caregiver PALY models
table9 <- data.frame(
  Metric = c("% of PALYs lost - mothers", "% of PALYs lost - fathers", "% of PALYs lost - all parents",
             "PALYs lost per parent-year (undiscounted)", "Employment relative to comparator (mothers / fathers)",
             "Productivity index - employed parents (mothers / fathers)", "Productivity index - all parents (incl. exit)"),
  This_model = c(percent(base$pct_lost_F, 0.1), percent(base$pct_lost_M, 0.1), percent(base$pct_lost_all, 0.1),
                 round(base$paly_per_parent_year, 3), paste(round(base$emp_rel_F, 3), "/", round(base$emp_rel_M, 3)),
                 paste(round(base$pi_emp_F, 3), "/", round(base$pi_emp_M, 3)), round(base$pi_overall, 3)),
  Sansom_2023_Angelman = c("53.1%", "25.2%", "38.4%", "-", "-", "-", "-"),
  This_model_on_Sansom_basis = c(percent(run_model(scen_def[[length(scen_def)]])$pct_lost_F, 0.1),
                                 percent(run_model(scen_def[[length(scen_def)]])$pct_lost_M, 0.1),
                                 percent(run_model(scen_def[[length(scen_def)]])$pct_lost_all, 0.1), "-", "-", "-", "-"))

# -----------------------------------------------------------------------------
# 8. Write tables
# -----------------------------------------------------------------------------
tabs <- list(table1_inputs = table1, table2_base_results = table2, table3_annual = table3,
             table4_decomposition = table4, table5_per_parent = table5, table6_dsa = table6,
             table7_scenarios = table7, table8_psa_summary = table8, table9_cross_validation = table9,
             psa_iterations = psa_iter)
for (n in names(tabs)) write.csv(tabs[[n]], file.path(out_dir, paste0(n, ".csv")), row.names = FALSE)
if (requireNamespace("openxlsx", quietly = TRUE)) {
  openxlsx::write.xlsx(tabs, file.path(out_dir, "all_tables.xlsx"))
}

# -----------------------------------------------------------------------------
# 9. Figures
# -----------------------------------------------------------------------------
theme_set(theme_minimal(base_size = 11) +
          theme(plot.title = element_text(face = "bold"), panel.grid.minor = element_blank()))
col1 <- "#1F3864"; col2 <- "#C55A11"; col3 <- "#7F7F7F"
save <- function(p, f, w = 8, h = 4.8) ggsave(file.path(out_dir, f), p, width = w, height = h, dpi = 300, bg = "white")

# Fig 1: model structure (drawn with ggplot2, no extra packages)
boxes <- data.frame(
  x = c(1, 3, 5, 7, 2.2, 5.8, 3, 6.3), y = c(3, 3, 3, 3, 1.8, 1.8, 0.6, 0.6),
  w = c(1.7, 1.7, 1.7, 1.7, 3.2, 3.2, 2.6, 2.2), h = 0.75,
  lab = c("Live births\n396,175 per year", "Child population\nageing + survival",
          "Autistic children\nx JKM rate (2025)", "152 parent groups\n2 per child, survival",
          "Comparator: no caregiving\nPALY = persons x ER\nQALY = persons x EQ-5D-5L norm",
          "Caregivers\nPALY = persons x ER x (1-L)(1-A)(1-P)\nA, P, utility decrement on primary caregiver",
          "PALYs and QALYs lost\ncomparator minus caregivers",
          "Cost of PALYs lost\nx RM125,752; 3% discount"),
  key = c(rep(FALSE, 6), TRUE, FALSE))
arrows_df <- data.frame(x = c(1.85, 3.85, 5.85, 7, 7, 2.2, 5.8, 4.3),
                        y = c(3, 3, 3, 2.62, 2.62, 1.42, 1.42, 0.6),
                        xend = c(2.15, 4.15, 6.15, 2.2, 5.8, 3, 3, 5.2),
                        yend = c(3, 3, 3, 2.18, 2.18, 0.98, 0.98, 0.6))
fig1 <- ggplot() +
  geom_rect(data = boxes, aes(xmin = x - w / 2, xmax = x + w / 2, ymin = y - h / 2, ymax = y + h / 2, fill = key),
            colour = col3, linewidth = 0.4) +
  geom_text(data = boxes, aes(x, y, label = lab), size = 3.4, lineheight = 0.95) +
  geom_segment(data = arrows_df, aes(x = x, y = y, xend = xend, yend = yend),
               arrow = arrow(length = unit(0.15, "cm"), type = "closed"), colour = col3) +
  scale_fill_manual(values = c(`FALSE` = "white", `TRUE` = "#DDEBF7"), guide = "none") +
  coord_cartesian(xlim = c(0, 8), ylim = c(0.1, 3.5)) + theme_void() +
  labs(title = "Figure 1. Model structure", subtitle = "Each parent is compared with the same parent without caregiving") +
  theme(plot.title = element_text(face = "bold"))
save(fig1, "fig1_model_structure.png", 10, 5)

# Fig 2: projected autistic children and parents
f2 <- rbind(data.frame(year = a$year, value = a$ld_children, series = "Registered autistic children (0-18)"),
            data.frame(year = a$year, value = a$parents, series = "Parents (alive)"))
fig2 <- ggplot(f2, aes(year, value, colour = series)) + geom_line(linewidth = 1) +
  scale_y_continuous(labels = label_comma(), limits = c(0, NA)) + scale_colour_manual(values = c(col1, col2)) +
  labs(title = "Figure 2. Projected registered children and their parents, 2026-2055",
       x = NULL, y = "Persons", colour = NULL) + theme(legend.position = "bottom")
save(fig2, "fig2_ld_children.png")

# Fig 3: annual PALYs and QALYs lost
f3 <- rbind(data.frame(year = a$year, value = a$paly_lost_F, series = "PALYs lost - mothers"),
            data.frame(year = a$year, value = a$paly_lost_M, series = "PALYs lost - fathers"),
            data.frame(year = a$year, value = a$qaly_lost, series = "QALYs lost"))
fig3 <- ggplot(f3, aes(year, value, colour = series)) + geom_line(linewidth = 1) +
  scale_y_continuous(labels = label_comma(), limits = c(0, NA)) +
  scale_colour_manual(values = c(col2, col1, col3)) +
  labs(title = "Figure 3. Annual PALYs and QALYs lost (undiscounted)", x = NULL, y = "Life-years",
       colour = NULL) + theme(legend.position = "bottom")
save(fig3, "fig3_annual_paly_qaly.png")

# Fig 4: annual cost, undiscounted vs discounted
f4 <- rbind(data.frame(year = a$year, value = a$cost / 1e9, series = "Undiscounted"),
            data.frame(year = a$year, value = a$cost * a$df / 1e9, series = "Discounted (3%)"))
fig4 <- ggplot(f4, aes(year, value, fill = series)) + geom_col(position = "dodge", width = 0.8) +
  scale_fill_manual(values = c(col2, col1)) + scale_y_continuous(labels = label_number(accuracy = 1)) +
  labs(title = "Figure 4. Annual cost of PALYs lost (RM billion, 2026 prices)", x = NULL, y = "RM billion",
       fill = NULL) + theme(legend.position = "bottom")
save(fig4, "fig4_annual_cost.png")

# Fig 5: decomposition of annual PALY loss
f5 <- rbind(data.frame(year = a$year, value = a$exit, channel = "Leaving the labour force"),
            data.frame(year = a$year, value = a$abs, channel = "Absenteeism"),
            data.frame(year = a$year, value = a$pres, channel = "Presenteeism"))
f5$channel <- factor(f5$channel, levels = c("Presenteeism", "Absenteeism", "Leaving the labour force"))
fig5 <- ggplot(f5, aes(year, value, fill = channel)) + geom_area() +
  scale_fill_manual(values = c(col1, "#8FAADC", col2)) + scale_y_continuous(labels = label_comma()) +
  labs(title = "Figure 5. Where the PALY loss comes from (undiscounted)", x = NULL, y = "PALYs lost",
       fill = NULL) + theme(legend.position = "bottom")
save(fig5, "fig5_decomposition.png")

# Fig 6: tornado (discounted cost)
base_cost <- base$cost_disc / 1e9
f6 <- table6
f6$Parameter <- factor(f6$Parameter, levels = rev(f6$Parameter))
f6l <- rbind(data.frame(Parameter = f6$Parameter, value = f6$Cost_low_bn, end = "Low input value"),
             data.frame(Parameter = f6$Parameter, value = f6$Cost_high_bn, end = "High input value"))
fig6 <- ggplot(f6l, aes(y = Parameter)) +
  geom_segment(aes(x = base_cost, xend = value, yend = Parameter, colour = end), linewidth = 6) +
  geom_vline(xintercept = base_cost, colour = "black") +
  scale_colour_manual(values = c(`Low input value` = "#8FAADC", `High input value` = col2)) +
  scale_x_continuous(labels = label_number(accuracy = 1)) +
  labs(title = "Figure 6. One-way sensitivity analysis: discounted cost of PALYs lost",
       subtitle = sprintf("Base case RM%.1f billion", base_cost), x = "RM billion", y = NULL, colour = NULL) +
  theme(legend.position = "bottom")
save(fig6, "fig6_tornado.png", 9, 5.5)

# Fig 7: scenarios (discounted cost)
f7 <- table7; f7$Scenario <- factor(f7$Scenario, levels = rev(f7$Scenario))
fig7 <- ggplot(f7, aes(Cost_bn_disc, Scenario, fill = startsWith(as.character(Scenario), "Base case"))) + geom_col(width = 0.7) +
  geom_text(aes(label = sprintf("%.1f", Cost_bn_disc)), hjust = -0.15, size = 3) +
  scale_fill_manual(values = c(`TRUE` = col2, `FALSE` = col1), guide = "none") +
  scale_x_continuous(expand = expansion(mult = c(0, 0.12))) +
  labs(title = "Figure 7. Scenario analyses", subtitle = "Discounted cost of PALYs lost, RM billion", x = "RM billion", y = NULL)
save(fig7, "fig7_scenarios.png", 9, 5.5)

# Fig 8: PSA scatter (PALYs lost vs cost)
fig8 <- ggplot(as.data.frame(psa), aes(paly_lost_disc / 1e6, cost_disc / 1e9)) +
  geom_point(alpha = 0.35, size = 1, colour = col1) +
  annotate("point", x = base$paly_lost_disc / 1e6, y = base$cost_disc / 1e9, colour = col2, size = 3) +
  labs(title = "Figure 8. Probabilistic sensitivity analysis (1,000 iterations)",
       subtitle = "Orange point = base case", x = "PALYs lost, discounted (million)", y = "Cost, discounted (RM billion)")
save(fig8, "fig8_psa_scatter.png", 7, 5)

# Fig 9: PSA distribution of discounted PALYs lost
fig9 <- ggplot(as.data.frame(psa), aes(paly_lost_disc / 1e6)) +
  geom_histogram(bins = 40, fill = col1, colour = "white") +
  geom_vline(xintercept = table8$P2.5[1] / 1e6, linetype = "dashed") +
  geom_vline(xintercept = table8$P97.5[1] / 1e6, linetype = "dashed") +
  geom_vline(xintercept = base$paly_lost_disc / 1e6, colour = col2, linewidth = 1) +
  labs(title = "Figure 9. Distribution of discounted PALYs lost (PSA)",
       subtitle = "Dashed = 95% uncertainty interval; orange = base case", x = "PALYs lost (million)", y = "Iterations")
save(fig9, "fig9_psa_histogram.png", 7, 4.5)

# -----------------------------------------------------------------------------
# 10. Console summary
# -----------------------------------------------------------------------------
cat("\nBase case (2026-2055, discounted 3%):\n")
cat(sprintf("  PALYs lost: %s (mothers %s; fathers %s)\n", fmt(base$paly_lost_disc),
            fmt(base$paly_lost_F_disc), fmt(base$paly_lost_M_disc)))
cat(sprintf("  QALYs lost: %s\n", fmt(base$qaly_lost_disc)))
cat(sprintf("  Cost of PALYs lost: RM%.1f billion\n", base$cost_disc / 1e9))
cat(sprintf("  PSA 95%% interval, PALYs lost: %s - %s\n", fmt(table8$P2.5[1]), fmt(table8$P97.5[1])))
cat(sprintf("\nTables and figures written to ./%s\n", out_dir))
