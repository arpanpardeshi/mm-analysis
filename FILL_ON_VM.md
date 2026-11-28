# Filling the placeholders on the VM

All files are in `MPN_analysis/outputs/chart_data/pharma_slides/` (or `outputs/report/slide_data_pack.xlsx`, one sheet per file).
To update a chart, right-click it in PowerPoint, choose **Edit Data**, paste the values, then delete the red PLACEHOLDER box.

| Slide | Placeholder | File | Rows | Column(s) |
|---|---|---|---|---|
| 2 (Insight 1) | Bar chart: ET / PV / MF × 4 symptoms | `slide1_burden_by_diagnosis.csv` | measure = Fatigue (exhaustion), Inactivity, Itching (pruritis), Early Satiety | `adjusted_mean` (one value per diagnosis) |
| 3 (Insight 2) | Bar chart: % high burden per treatment | `slide2_pv_burden_by_treatment.csv` | measure = MPN 10 Total Symptom Score | `pct_high_burden` (check `n_patients` matches the labels) |
| 3 (Insight 2) | Orb "XX%" | `slide2_tss50_response.csv` | group = PV | `pct_TSS50_response` |
| 4 (Insight 3) | 100% stacked bar per arm | `slide3_anxiety_distribution.csv` | arm = Hydroxycarbamide, Pegasys, Besremi, Interferon (unspecified), Interferon (any) | `pct_level1_none`, `pct_level2_slight`, `pct_level3_moderate`, and `pct_level4_severe` + `pct_level5_extreme` added together |
| 4 (Insight 3) | Red line in "What we found" | `slide3_interferon_estimates.csv` | model = LMM V3_RI_agesex_time, measure = Anxiety / Depression, contrast = Interferon (any) vs Hydroxycarbamide | `estimate`, `lcl`, `ucl`, `p_fdr` |

Rows with `suppressed = TRUE` (fewer than 5 patients) must stay blank on the slide.
