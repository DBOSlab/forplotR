testthat::skip_if_not_installed("DBI")
testthat::skip_if_not_installed("duckdb")

# A field sheet as forplotR users fill it: plot metadata on row 1 (above some
# of the header cells) and the column names on row 2.
.fs_write_field_sheet <- function() {
  hdr <- c(
    "New Tag No", "New Stem Grouping", "T1", "T2", "X", "Y", "Family",
    "Original determination", "Morphospecies", "D", "POM", "ExtraD", "ExtraPOM",
    "Flag1", "Flag2", "Flag3", "LI", "CI", "CF", "CD1", "nrdups", "Height",
    "Voucher", "Silica", "Collected", "Census Notes"
  )
  body <- as.data.frame(matrix(NA_character_, nrow = 2, ncol = length(hdr)),
                        stringsAsFactors = FALSE)
  names(body) <- hdr
  body$`New Tag No` <- c("1", "2")
  body$T1 <- c("1", "1")
  body$X <- c("2", "5")
  body$Y <- c("3", "6")
  body$Family <- c("Lauraceae", "Fabaceae")
  body$`Original determination` <- c("Ocotea indet", "Arapatiella psilophylla")
  # Free text that must never be read as the determination
  body$Morphospecies <- c("casca doce", "det A. Silva 5/11/25")
  body$D <- c("150", "230")
  body$POM <- c("1300", "1300")
  body$Voucher <- c("HM100", "HM101")
  body$Collected <- c("Yes", "Yes")

  meta <- as.data.frame(matrix(NA_character_, nrow = 1, ncol = length(hdr)),
                        stringsAsFactors = FALSE)
  meta[1, 1] <- "Plotcode: TST01"
  meta[1, 2] <- "Plot Name: Test plot"
  meta[1, 10] <- "Date: 01/01/2020"
  meta[1, 13] <- "Team: A. Silva"

  p <- tempfile(fileext = ".xlsx")
  wb <- openxlsx::createWorkbook()
  openxlsx::addWorksheet(wb, "Data")
  openxlsx::writeData(wb, "Data", meta, startRow = 1, colNames = FALSE)
  openxlsx::writeData(wb, "Data", body, startRow = 2, colNames = TRUE)
  openxlsx::saveWorkbook(wb, p, overwrite = TRUE)
  p
}

.fs_write_occurrence <- function(dir) {
  occ <- data.frame(
    collectionCode = c("RB", "RB"),
    catalogNumber = c("RB100", "RB101"),
    occurrenceID = c("occ100", "occ101"),
    recordedBy = c("H. Medeiros", "H. Medeiros"),
    recordNumber = c("100", "101"),
    family = c("Lauraceae", "Fabaceae"),
    genus = c("Ocotea", "Arapatiella"),
    specificEpithet = c("pulchella", "psilophylla"),
    infraspecificEpithet = c("", ""),
    taxonRank = c("species", "species"),
    scientificName = c("Ocotea pulchella", "Arapatiella psilophylla (Harms) R.S.Cowan"),
    identifiedBy = c("Det A", "Det B"),
    dateIdentified = c("2020-01-01", "2020-01-02"),
    stringsAsFactors = FALSE
  )
  sub <- file.path(dir, "dwca_rb")
  dir.create(sub, recursive = TRUE, showWarnings = FALSE)
  utils::write.table(occ, file.path(sub, "occurrence.txt"), sep = "\t",
                     row.names = FALSE, quote = FALSE, na = "")
  invisible(dir)
}

.fs_mocks <- function(env = parent.frame()) {
  testthat::local_mocked_bindings(
    .arg_check_herbarium = function(x) invisible(TRUE),
    .parse_census_identity = function(voucher, collector_fallback = NULL, collector_codes = NULL) {
      nums <- gsub("\\D+", "", as.character(voucher))
      data.frame(
        collector_raw = "H. Medeiros", number_raw = nums, number_clean = nums,
        primary_key = paste0("hmedeiros||", nums),
        fallback_key = paste0("medeiros||", nums),
        stringsAsFactors = FALSE
      )
    },
    .split_recordedby_people = function(recordedBy) "H. Medeiros",
    .collector_tokens_one = function(name_raw) c(primary = "hmedeiros", fallback = "medeiros"),
    .package = "forplotR",
    .env = env
  )
}

testthat::test_that("field sheets are compared on Original determination, not Morphospecies", {
  fp <- .fs_write_field_sheet()
  occ_dir <- .fs_write_occurrence(tempfile("occdir_"))
  .fs_mocks()

  out <- forplot_crossdet(fp, input_type = "field_sheet", herbaria = "RB",
                          path = occ_dir, save = FALSE)

  testthat::expect_equal(out$matches$voucher, "HM100")
  testthat::expect_equal(out$matches$inventory_species, "Ocotea indet")
  testthat::expect_equal(out$matches$diagnostic_class, "inventory_indet_herbarium_det")

  diag_n <- stats::setNames(out$diagnostics$n, out$diagnostics$diagnostic_class)
  testthat::expect_equal(unname(diag_n["same_determination"]), 1)
  testthat::expect_false("different_determination" %in% names(diag_n))
})

testthat::test_that("loading names the herbarium when it has no records", {
  fp <- .fs_write_field_sheet()
  occ_dir <- .fs_write_occurrence(tempfile("occdir_"))
  .fs_mocks()

  testthat::expect_error(
    forplot_crossdet(fp, input_type = "field_sheet", herbaria = "HUEFS",
                     path = occ_dir, save = FALSE),
    "No records were loaded for herbarium 'HUEFS'"
  )
})

testthat::test_that("every read attempt is tried and the last read error is reported", {
  fp <- .fs_write_field_sheet()
  occ_dir <- .fs_write_occurrence(tempfile("occdir_"))
  .fs_mocks()

  # DuckDB reads almost any text file, so the failing read is simulated.
  real_exec <- DBI::dbExecute
  n_insert <- 0L
  testthat::local_mocked_bindings(
    dbExecute = function(conn, statement, ...) {
      if (startsWith(statement, "INSERT INTO occ ")) {
        n_insert <<- n_insert + 1L
        stop("simulated read failure ", n_insert)
      }
      real_exec(conn, statement, ...)
    },
    .package = "DBI"
  )

  testthat::expect_error(
    forplot_crossdet(fp, input_type = "field_sheet", herbaria = "RB",
                     path = occ_dir, save = FALSE),
    "No records were loaded for herbarium 'RB'.\nLast read error: simulated read failure 4",
    fixed = TRUE
  )
  testthat::expect_equal(n_insert, 4L)
})

testthat::test_that("the FP query reader takes Original determination over Morphospecies", {
  # Not a complete field sheet, so the reader picks each column by name
  sheet <- data.frame(
    `Tag No` = c("1", "2"), T1 = c("1", "1"), X = c("2", "5"), Y = c("3", "6"),
    Family = c("Lauraceae", "Fabaceae"),
    `Original determination` = c("Ocotea indet", "Arapatiella psilophylla"),
    Morphospecies = c("casca doce", "det A. Silva 5/11/25"),
    D = c("150", "230"), Voucher = c("HM100", "HM101"),
    check.names = FALSE, stringsAsFactors = FALSE
  )
  p <- tempfile(fileext = ".xlsx")
  openxlsx::write.xlsx(sheet, p)

  out <- .fp_query_to_field_sheet_df(p)

  testthat::expect_equal(out$`Original determination`, c("Ocotea indet", "Arapatiella psilophylla"))
  testthat::expect_equal(out$Morphospecies, c("casca doce", "det A. Silva 5/11/25"))
})
