# =============================================================================
# tools/fill_slides.R - fill the red PLACEHOLDER items in the MPN insight deck
# with the aggregate numbers in outputs/chart_data/pharma_slides/, on the VM.
#
#   1. Open MPN_analysis.Rproj (or setwd() to the MPN_analysis folder).
#   2. source("tools/fill_slides.R")
#
# Input deck  : DECK_IN if set, else the first that exists of
#               ../MPN_v2.pptx, outputs/report/MPN_v2.pptx, outputs/report/MPN_insights.pptx
# Output deck : outputs/report/MPN_v2_filled.pptx  (the input is never changed)
# Updates the native chart data (chart cache AND the embedded workbook, so
# "Edit Data" shows the same numbers), the TSS50 orb, the interferon estimate
# line, and removes the red placeholder boxes. Rows with suppressed = TRUE stay blank.
# Needs only base R + the 'zip' package (installed with officer); no internet.
# =============================================================================
PROJ_ROOT <- if (requireNamespace("here", quietly = TRUE)) here::here() else getwd()
source(file.path(PROJ_ROOT, "R", "00_setup.R"))
SD <- file.path(OUT_CHART, "pharma_slides")
cand <- c(if (exists("DECK_IN")) DECK_IN, file.path(PROJ_ROOT, "..", "MPN_v2.pptx"), file.path(OUT_REPORT, "MPN_v2.pptx"), file.path(OUT_REPORT, "MPN_insights.pptx"))
deck_in <- cand[file.exists(cand)][1]
if (is.na(deck_in)) stop("Deck not found. Set DECK_IN <- \"C:/path/to/MPN_v2.pptx\" and source again.")
deck_out <- file.path(OUT_REPORT, "MPN_v2_filled.pptx")
cat("Deck in :", normalizePath(deck_in), "\nData    :", SD, "\n")

rd <- function(f) { p <- file.path(SD, f); if (!file.exists(p)) { message("  missing: ", f, " (placeholder kept)"); return(NULL) }
  read.csv(p, stringsAsFactors = FALSE, check.names = FALSE) }
num <- function(x) suppressWarnings(as.numeric(x))
ok_row <- function(d) if ("suppressed" %in% names(d)) !(d$suppressed %in% c(TRUE, "TRUE")) else rep(TRUE, nrow(d))
fx <- function(v, d = 2) formatC(v, format = "f", digits = d)
sgn <- function(v, d = 2) paste0(ifelse(v >= 0, "+", "\u2212"), fx(abs(v), d))
esc <- function(s) { s <- gsub("&", "&amp;", s, fixed = TRUE); s <- gsub("<", "&lt;", s, fixed = TRUE); gsub(">", "&gt;", s, fixed = TRUE) }
log_ <- character(0); note <- function(...) { m <- paste0(...); log_ <<- c(log_, m); cat("  ", m, "\n") }

# ---- unpack ------------------------------------------------------------------
tmp <- file.path(tempdir(), paste0("deck_", format(Sys.time(), "%H%M%S"))); dir.create(tmp)
utils::unzip(deck_in, exdir = tmp)
rf <- function(p) paste(readLines(p, warn = FALSE, encoding = "UTF-8"), collapse = "\n")
wf <- function(x, p) { con <- file(p, open = "wb"); writeBin(charToRaw(enc2utf8(x)), con); close(con) }
rezip <- function(dir, out) {
  files <- list.files(dir, recursive = TRUE, all.files = TRUE, no.. = TRUE)
  files <- c("[Content_Types].xml", setdiff(files, "[Content_Types].xml"))
  if (file.exists(out)) file.remove(out)
  if (requireNamespace("zip", quietly = TRUE)) zip::zip(out, files = files, root = dir, mode = "mirror")
  else { old <- setwd(dir); on.exit(setwd(old)); r <- utils::zip(normalizePath(out, mustWork = FALSE), files, flags = "-X -q")
    if (r != 0) stop("No zip tool: install the 'zip' package or Rtools") }
}

slides <- list.files(file.path(tmp, "ppt", "slides"), pattern = "^slide\\d+\\.xml$", full.names = TRUE)
find_slide <- function(key) { for (s in slides) if (grepl(key, rf(s), fixed = TRUE)) return(s); NA }
chart_of <- function(slide) { r <- rf(file.path(dirname(slide), "_rels", paste0(basename(slide), ".rels")))
  t <- regmatches(r, regexpr("charts/chart\\d+\\.xml", r)); if (!length(t)) NA else file.path(tmp, "ppt", t) }
emb_of <- function(chart) { r <- rf(file.path(dirname(chart), "_rels", paste0(basename(chart), ".rels")))
  t <- regmatches(r, regexpr("embeddings/[^\"]+\\.xlsx", r)); if (!length(t)) NA else file.path(tmp, "ppt", t) }

# ---- chart editing -----------------------------------------------------------
# vals: matrix [categories x series] in chart order; NA = blank
set_chart <- function(chart, vals, digits = 3, relabel = NULL) {
  x <- rf(chart)
  sers <- gregexpr("<c:ser>.*?</c:ser>", x, perl = TRUE)[[1]]; ml <- attr(sers, "match.length")
  blocks <- substring(x, sers, sers + ml - 1)
  if (length(blocks) != ncol(vals)) stop(basename(chart), ": expected ", ncol(vals), " series, found ", length(blocks))
  for (j in seq_along(blocks)) {
    b <- blocks[j]; v <- vals[, j]
    pts <- paste0(vapply(seq_along(v), function(i) if (is.na(v[i])) "" else sprintf("<c:pt idx=\"%d\"><c:v>%s</c:v></c:pt>", i - 1, format(round(v[i], digits), scientific = FALSE)), ""), collapse = "")
    vb <- regmatches(b, regexpr("<c:val>.*?</c:val>", b, perl = TRUE))
    nb <- sub("(<c:ptCount val=\"\\d+\"/>).*?(\\s*</c:numCache>)", paste0("\\1", gsub("\\\\", "\\\\\\\\", pts), "\\2"), vb, perl = TRUE)
    b <- sub(vb, nb, b, fixed = TRUE); x <- sub(blocks[j], b, x, fixed = TRUE)
  }
  if (!is.null(relabel)) for (k in names(relabel)) x <- gsub(paste0("<c:v>", esc(k), "</c:v>"), paste0("<c:v>", esc(relabel[[k]]), "</c:v>"), x, fixed = TRUE)
  wf(x, chart)
  # embedded workbook (what "Edit Data" opens)
  e <- emb_of(chart); if (is.na(e)) return(invisible())
  ed <- file.path(tempdir(), paste0("emb_", basename(e))); unlink(ed, recursive = TRUE); dir.create(ed); utils::unzip(e, exdir = ed)
  sp <- file.path(ed, "xl", "worksheets", "sheet1.xml"); s <- rf(sp)
  for (j in seq_len(ncol(vals))) for (i in seq_len(nrow(vals))) {
    ref <- paste0(LETTERS[j + 1], i + 1); v <- vals[i, j]
    new <- if (is.na(v)) sprintf("<c r=\"%s\"/>", ref) else sprintf("<c r=\"%s\"><v>%s</v></c>", ref, format(round(v, digits), scientific = FALSE))
    s <- sub(sprintf("<c r=\"%s\"(/>|><v>[^<]*</v></c>)", ref), new, s)
  }
  wf(s, sp)
  if (!is.null(relabel)) { ssp <- file.path(ed, "xl", "sharedStrings.xml"); ss <- rf(ssp)
    for (k in names(relabel)) ss <- gsub(paste0("<t>", esc(k), "</t>"), paste0("<t>", esc(relabel[[k]]), "</t>"), ss, fixed = TRUE); wf(ss, ssp) }
  rezip(ed, e)
}
drop_placeholder_boxes <- function(slide) {
  x <- rf(slide)
  m <- gregexpr("<p:sp>.*?</p:sp>", x, perl = TRUE)[[1]]; bl <- substring(x, m, m + attr(m, "match.length") - 1)
  kill <- bl[grepl("name=\"Placeholder tag\"", bl, fixed = TRUE) | (grepl(">PLACEHOLDER: ", bl, fixed = TRUE) & !grepl("What we found", bl, fixed = TRUE))]
  for (k in kill) x <- sub(k, "", x, fixed = TRUE)
  x <- gsub(" (PLACEHOLDER)", "", x, fixed = TRUE)
  wf(x, slide); length(kill)
}
replace_run <- function(x, old_text, new_text, color = NULL) {   # replace the text (and colour) of the run holding old_text
  r <- gregexpr("<a:r>.*?</a:r>", x, perl = TRUE)[[1]]; runs <- substring(x, r, r + attr(r, "match.length") - 1)
  hit <- runs[grepl(paste0(">", esc(old_text), "</a:t>"), runs, fixed = TRUE)]
  if (!length(hit)) return(x)
  nr <- sub(paste0(">", esc(old_text), "</a:t>"), paste0(">", esc(new_text), "</a:t>"), hit[1], fixed = TRUE)
  if (!is.null(color)) nr <- gsub("srgbClr val=\"C0392B\"", paste0("srgbClr val=\"", color, "\""), nr, fixed = TRUE)
  if (!nzchar(new_text)) nr <- ""
  sub(hit[1], nr, x, fixed = TRUE)
}

# ---- Insight 1: symptom scores by subtype -----------------------------------
s1 <- find_slide("Insight 1"); d <- rd("slide1_burden_by_diagnosis.csv")
if (!is.na(s1) && !is.null(d)) {
  meas <- c("Fatigue (exhaustion)", "Inactivity", "Itching (pruritis)", "Early Satiety"); dg <- c("ET", "PV", "MF")
  v <- sapply(dg, function(g) sapply(meas, function(m) { r <- d[d$measure == m & d$diagnosis == g & ok_row(d), ]; if (nrow(r)) num(r$adjusted_mean[1]) else NA }))
  v <- matrix(v, nrow = length(meas))
  # measures not exported by step 08 (e.g. Inactivity, Early Satiety): same adjusted model, computed here from the weekly data
  miss <- meas[rowSums(!is.na(v)) == 0 & !meas %in% d$measure]
  wkf <- file.path(OUT_INTER, "analysis_weekly.rds")
  if (length(miss) && file.exists(wkf)) {
    wk <- readRDS(wkf)
    for (m in miss) {
      dd <- wk[wk$measure == m, ]; dd$age_c <- (dd$age - 60) / 10; dd <- dd[complete.cases(dd[, c("age_c", "sex")]), ]
      dd <- dd[dd$userid %in% names(which(table(dd$userid) >= MIN_OBS_PATIENT)), ]
      np <- tapply(dd$userid, dd$diag, function(z) length(unique(z))); okg <- intersect(dg, names(np)[np >= 5])
      dd <- dd[dd$diag %in% okg, ]; dd$diag <- factor(dd$diag, levels = okg)
      if (length(okg) < 2) next
      f <- fit_lmm(value ~ diag + age_c + sex + t_years + (1 | userid), dd); if (is_failed(f)) next
      for (g in okg) { nd <- dd; nd$diag <- factor(g, levels = okg); v[match(m, meas), match(g, dg)] <- mean(predict(f, newdata = nd, re.form = NA)) }
      note("Insight 1: ", m, " adjusted means computed from analysis_weekly.rds")
    }
  }
  set_chart(chart_of(s1), v, 2); n <- drop_placeholder_boxes(s1)
  note("Insight 1 chart filled (", sum(!is.na(v)), "/12 values); ", n, " placeholder box(es) removed")
}

# ---- Insight 2: % high burden by treatment + TSS50 orb -----------------------
s2 <- find_slide("Insight 2"); d <- rd("slide2_pv_burden_by_treatment.csv")
if (!is.na(s2) && !is.null(d)) {
  arms <- c("Interferon (any)", "Ruxolitinib", "Hydroxycarbamide", "Aspirin only", "Other meds only")
  old_lab <- c("Interferon (any), n=36", "Ruxolitinib, n=34", "Hydroxycarbamide, n=32", "Aspirin only, n=21", "Other meds only, n=6")
  t <- d[d$measure == "MPN 10 Total Symptom Score", ]
  v <- sapply(arms, function(a) { r <- t[t$treatment == a & ok_row(t), ]; if (nrow(r)) num(r$pct_high_burden[1]) else NA })
  nn <- sapply(arms, function(a) { r <- t[t$treatment == a, ]; if (nrow(r) && !is.na(num(r$n_patients[1]))) num(r$n_patients[1]) else NA })
  rel <- setNames(ifelse(is.na(nn), old_lab, paste0(arms, ", n=", nn)), old_lab)
  set_chart(chart_of(s2), matrix(v, ncol = 1), 1, relabel = rel)
  other <- setdiff(unique(t$treatment), arms); if (length(other)) note("Insight 2: groups in the CSV not on the chart: ", paste(other, collapse = ", "))
  note("Insight 2 chart filled (", sum(!is.na(v)), "/5 values)")
}
d <- rd("slide2_tss50_response.csv")
if (!is.na(s2) && !is.null(d)) {
  r <- d[d$group == "PV" & ok_row(d), ]; x <- rf(s2)
  if (nrow(r) && !is.na(num(r$pct_TSS50_response[1]))) {
    x <- replace_run(x, "XX%", paste0(round(num(r$pct_TSS50_response[1])), "%"), color = "6559FF")
    x <- replace_run(x, "Placeholder: slide2_tss50_response.csv", paste0("(n=", r$n_patients[1], ")"), color = "666666")
    wf(x, s2); note("Insight 2 orb: ", round(num(r$pct_TSS50_response[1])), "% TSS50 response (n=", r$n_patients[1], ")")
  } else note("Insight 2 orb: PV row missing or suppressed - left as placeholder")
}
if (!is.na(s2)) { n <- drop_placeholder_boxes(s2); note("Insight 2: ", n, " placeholder box(es) removed") }

# ---- Insight 3: anxiety distribution + interferon estimate --------------------
s3 <- find_slide("Insight 3"); d <- rd("slide3_anxiety_distribution.csv")
if (!is.na(s3) && !is.null(d)) {
  arms <- c("Hydroxycarbamide", "Pegasys", "Besremi", "Interferon (unspecified)", "Interferon (any)")
  g <- function(a, col) { r <- d[d$arm == a & ok_row(d), ]; if (nrow(r)) num(r[[col]][1]) else NA }
  v <- cbind(sapply(arms, g, "pct_level1_none"), sapply(arms, g, "pct_level2_slight"), sapply(arms, g, "pct_level3_moderate"),
             sapply(arms, g, "pct_level4_severe") + sapply(arms, g, "pct_level5_extreme"))
  set_chart(chart_of(s3), v, 1); note("Insight 3 chart filled (", sum(!is.na(v[, 1])), "/5 arms)")
}
d <- rd("slide3_interferon_estimates.csv")
if (!is.na(s3) && !is.null(d)) {
  r <- d[grepl("V3_RI_agesex_time", d$model) & d$measure == "Anxiety / Depression" & d$contrast == "Interferon (any) vs Hydroxycarbamide", ]
  x <- rf(s3)
  if (nrow(r)) {
    txt <- sprintf("%s (95%% CI %s to %s); FDR p%s", sgn(num(r$estimate[1])), fx(num(r$lcl[1])), fx(num(r$ucl[1])),
                   { p <- num(r$p_fdr[1]); if (p < 0.001) "<0.001" else paste0("=", formatC(p, format = "f", digits = 3)) })
    x <- replace_run(x, "PLACEHOLDER: estimate (95% CI) from slide3_interferon_estimates.csv", txt, color = "181C1F")
    wf(x, s3); note("Insight 3 estimate: ", txt)
  } else note("Insight 3 estimate: row not found - left as placeholder")
}
if (!is.na(s3)) { n <- drop_placeholder_boxes(s3); note("Insight 3: ", n, " placeholder box(es) removed") }

# ---- repack ------------------------------------------------------------------
rezip(tmp, deck_out)
left <- sum(sapply(slides, function(s) grepl("PLACEHOLDER|XX%", rf(s))))
cat("\nSaved:", normalizePath(deck_out), "\n")
cat(if (left) sprintf("Note: %d slide(s) still contain placeholder text (missing or suppressed data) - check them.\n", left) else "All placeholders filled.\n")
cat("Open it in PowerPoint and check every number before use. Rewrite the 'So what' lines if the numbers change the story.\n")
