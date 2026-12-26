test_that("toxlsx works correctly with a simple data frame", {
  iris %>% toxlsx(path = tempdir())
  new_table <- openxlsx::read.xlsx(file.path(tempdir(),"Export.xlsx"),
                                   sheet = "Sheet 1",
                                   rows = 3:153, cols = 2:6)
  expect_equal(nrow(iris), nrow(new_table))
  expect_equal(ncol(iris), ncol(new_table))
  expect_true("Sheet 1" %in% openxlsx::getSheetNames(file.path(tempdir(),"Export.xlsx")))
})

test_that("toxlsx works correctly with a list", {
  list(iris,cars) |> toxlsx(path = tempdir())
  new_table_iris <- openxlsx::read.xlsx(file.path(tempdir(),"Export.xlsx"),
                                        sheet = "Sheet 1",
                                        rows = 3:153, cols = 2:6)
  expect_equal(nrow(iris), nrow(new_table_iris))
  expect_equal(ncol(iris), ncol(new_table_iris))

  new_table_cars <- openxlsx::read.xlsx(file.path(tempdir(),"Export.xlsx"),
                                        sheet = "Sheet 2",
                                        rows = 3:53, cols = 2:12)
  expect_equal(cars, new_table_cars)
  expect_equal(nrow(cars), nrow(new_table_cars))
  expect_equal(ncol(cars), ncol(new_table_cars))
  expect_true("Sheet 1" %in% openxlsx::getSheetNames(file.path(tempdir(),"Export.xlsx")))
  expect_true("Sheet 2" %in% openxlsx::getSheetNames(file.path(tempdir(),"Export.xlsx")))
})

test_that("toxlsx works correctly with mergecol argument", {
  iris %>% toxlsx(path = tempdir(), mergecol = "Species")

  new_table <- openxlsx::read.xlsx(file.path(tempdir(),"Export.xlsx"),
                                   sheet = "Sheet 1",
                                   rows = 3:153, cols = 2:6)
  expect_equal(nrow(iris), nrow(new_table))
  expect_equal(ncol(iris), ncol(new_table))
})

test_that("toxlsx works correctly with several data frames in a same sheet", {
  list(iris,cars) %>%
    toxlsx(tosheet = list("iris" = "mydata",
                          "cars" = "mydata"),
           footnote1 = list("iris" = "The data set contains 3 classes of 50 instances each, where each class refers to a type of iris plant.",
                            "cars" = "The data give the speed of cars and the distances taken to stop. Note that the data were recorded in the 1920s."),
           footnote2 = list("iris" = "Predicted attribute: class of iris plant.",
                            "cars" = "Data recorded in the 1920s"),
           footnote3 = list("iris" = "Source : R.A. Fisher",
                            "cars" = "Source : M. Ezekiel"),
           path = tempdir())

  new_table_iris <- openxlsx::read.xlsx(file.path(tempdir(),"Export.xlsx"),
                                   sheet = "mydata",
                                   rows = 3:153, cols = 2:6)
  expect_equal(nrow(iris), nrow(new_table_iris))
  expect_equal(ncol(iris), ncol(new_table_iris))

  new_table_cars <- openxlsx::read.xlsx(file.path(tempdir(),"Export.xlsx"),
                                   sheet = "mydata",
                                   rows = 163:213, cols = 2:3)
  expect_equal(cars, new_table_cars)
  expect_equal(nrow(cars), nrow(new_table_cars))
  expect_equal(ncol(cars), ncol(new_table_cars))
})

test_that("toxlsx works correctly with a lot of specifications", {

    list(iris,cars) %>%
    toxlsx(tosheet = list("iris" = "first",
                          "cars" = "second"),
           title = list("iris" = "Table iris",
                        "cars" = "Table cars"),
           # The `columnstyle` argument is optional in toxlsx().
           # It is used only if you want to specify the format of each column
           columnstyle = list("iris" = list("c1" = "decimal",
                                            "c2" = "decimal",
                                            "c3" = "number",
                                            "c4" = "number",
                                            "c5" = "character"),
                              "cars" =  list("c1" = "number",
                                             "c2" = "number")),
           footnote1 = list("iris" = "The data set contains 3 classes of 50 instances each, where each class refers to a type of iris plant.",
                            "cars" = "The data give the speed of cars and the distances taken to stop. Note that the data were recorded in the 1920s."),
           footnote2 = list("iris" = "Predicted attribute: class of iris plant.",
                            "cars" = "Data recorded in the 1920s"),
           footnote3 = list("iris" = "Source : R.A. Fisher",
                            "cars" = "Source : M. Ezekiel"),
           filename = "Results",
           path = tempdir())

  new_table_iris <- openxlsx::read.xlsx(file.path(tempdir(),"Results.xlsx"),
                                        sheet = "first",
                                        rows = 3:153, cols = 2:6)
  expect_equal(nrow(iris), nrow(new_table_iris))
  expect_equal(ncol(iris), ncol(new_table_iris))

  new_table_cars <- openxlsx::read.xlsx(file.path(tempdir(),"Results.xlsx"),
                                        sheet = "second",
                                        rows = 3:53, cols = 2:3)
  expect_equal(cars, new_table_cars)
  expect_equal(nrow(cars), nrow(new_table_cars))
  expect_equal(ncol(cars), ncol(new_table_cars))
})

# Table of Contents tests -----
test_that("toxlsx creates a Table of Contents sheet when requested", {
  iris %>% toxlsx(path = tempdir(), table_of_contents = TRUE)
  sheets <- openxlsx::getSheetNames(file.path(tempdir(), "Export.xlsx"))
  expect_true("Table of Contents" %in% sheets)
})

# startRow tests -----
test_that("toxlsx leaves blank rows before the table when startRow is set", {
  out_dir <- tempfile("tablexlsx_startrow_")
  dir.create(out_dir)
  on.exit(unlink(out_dir, recursive = TRUE), add = TRUE)

  toxlsx(iris, path = out_dir, startRow = 10)
  out_file <- file.path(out_dir, "Export.xlsx")

  blank_rows <- suppressWarnings(
    openxlsx::read.xlsx(out_file, sheet = "Sheet 1", rows = 1:9, colNames = FALSE, skipEmptyRows = FALSE)
  )
  expect_null(blank_rows)

  title_cell <- openxlsx::read.xlsx(out_file, sheet = "Sheet 1", rows = 10, cols = 1, colNames = FALSE)
  expect_equal(title_cell[1, 1], "iris")

  new_table <- openxlsx::read.xlsx(out_file, sheet = "Sheet 1", rows = 12:162, cols = 2:6)
  expect_equal(nrow(iris), nrow(new_table))
  expect_equal(ncol(iris), ncol(new_table))
})

test_that("toxlsx supports scalar and named list startRow for multiple sheets", {
  out_dir <- tempfile("tablexlsx_startrow_list_")
  dir.create(out_dir)
  on.exit(unlink(out_dir, recursive = TRUE), add = TRUE)

  list(iris, cars) |>
    toxlsx(
      path = out_dir,
      startRow = list("iris" = 10, "cars" = 5),
      filename = "NamedList"
    )
  out_file <- file.path(out_dir, "NamedList.xlsx")

  expect_null(suppressWarnings(
    openxlsx::read.xlsx(out_file, sheet = "Sheet 1", rows = 1:9, colNames = FALSE, skipEmptyRows = FALSE)
  ))
  new_iris <- openxlsx::read.xlsx(out_file, sheet = "Sheet 1", rows = 12:162, cols = 2:6)
  expect_equal(dim(new_iris), dim(iris))

  expect_null(suppressWarnings(
    openxlsx::read.xlsx(out_file, sheet = "Sheet 2", rows = 1:4, colNames = FALSE, skipEmptyRows = FALSE)
  ))
  new_cars <- openxlsx::read.xlsx(out_file, sheet = "Sheet 2", rows = 7:57, cols = 2:3)
  expect_equal(new_cars, cars)

  list(iris, cars) |>
    toxlsx(
      path = out_dir,
      startRow = list("iris" = 8),
      filename = "PartialList"
    )
  partial_file <- file.path(out_dir, "PartialList.xlsx")
  expect_equal(
    dim(openxlsx::read.xlsx(partial_file, sheet = "Sheet 1", rows = 10:160, cols = 2:6)),
    dim(iris)
  )
  expect_equal(
    openxlsx::read.xlsx(partial_file, sheet = "Sheet 2", rows = 3:53, cols = 2:3),
    cars
  )
})

test_that("toxlsx shifts subsequent tables on the same sheet when startRow is set", {
  out_dir <- tempfile("tablexlsx_startrow_same_")
  dir.create(out_dir)
  on.exit(unlink(out_dir, recursive = TRUE), add = TRUE)

  list(iris, cars) |>
    toxlsx(
      tosheet = "mydata",
      path = out_dir,
      startRow = 10
    )
  out_file <- file.path(out_dir, "Export.xlsx")

  expect_null(suppressWarnings(
    openxlsx::read.xlsx(out_file, sheet = "mydata", rows = 1:9, colNames = FALSE, skipEmptyRows = FALSE)
  ))
  new_iris <- openxlsx::read.xlsx(out_file, sheet = "mydata", rows = 12:162, cols = 2:6)
  expect_equal(dim(new_iris), dim(iris))

  new_cars <- openxlsx::read.xlsx(out_file, sheet = "mydata", rows = 172:222, cols = 2:3)
  expect_equal(new_cars, cars)
})

test_that("toxlsx validates startRow values", {
  out_dir <- tempfile("tablexlsx_startrow_err_")
  dir.create(out_dir)
  on.exit(unlink(out_dir, recursive = TRUE), add = TRUE)

  expect_error(toxlsx(iris, path = out_dir, startRow = 0))
  expect_error(toxlsx(iris, path = out_dir, startRow = -2))
  expect_error(toxlsx(iris, path = out_dir, startRow = 1.5))
  expect_error(toxlsx(iris, path = out_dir, startRow = "10"))
  expect_error(toxlsx(iris, path = out_dir, startRow = NA_real_))
  expect_error(toxlsx(iris, path = out_dir, startRow = NULL))
  expect_error(toxlsx(iris, path = out_dir, startRow = c(1, 2)))
  expect_error(toxlsx(list(iris, cars), path = out_dir, startRow = list(10, 5)))
})

test_that("toxlsx works with startRow alongside mergecol, bygroup, and asTable", {
  out_dir <- tempfile("tablexlsx_startrow_opts_")
  dir.create(out_dir)
  on.exit(unlink(out_dir, recursive = TRUE), add = TRUE)

  toxlsx(iris, path = out_dir, startRow = 10, mergecol = "Species", filename = "Merge")
  merge_file <- file.path(out_dir, "Merge.xlsx")
  expect_equal(
    dim(openxlsx::read.xlsx(merge_file, sheet = "Sheet 1", rows = 12:162, cols = 2:6)),
    dim(iris)
  )

  toxlsx(iris, path = out_dir, startRow = 10, bygroup = "Species", groupname = TRUE, filename = "Group")
  group_file <- file.path(out_dir, "Group.xlsx")
  expect_null(suppressWarnings(
    openxlsx::read.xlsx(group_file, sheet = "Sheet 1", rows = 1:9, colNames = FALSE, skipEmptyRows = FALSE)
  ))
  expect_equal(
    openxlsx::read.xlsx(group_file, sheet = "Sheet 1", rows = 13, cols = 2, colNames = FALSE)[1, 1],
    "Species = setosa"
  )

  toxlsx(cars, path = out_dir, startRow = 10, asTable = TRUE, filename = "AsTable")
  astable_file <- file.path(out_dir, "AsTable.xlsx")
  expect_equal(
    openxlsx::read.xlsx(astable_file, sheet = "Sheet 1", rows = 12:62, cols = 2:3),
    cars
  )
})

# TEST COMMENTED BECAUSE CANNOT BE TESTED IN GHA
# test_that("mafonction opens workbook when automaticopen is TRUE", {
#
#   temp_dir <- tempfile()
#   dir.create(temp_dir)
#
#   toxlsx(
#     object = iris,
#     path = temp_dir,
#     automaticopen = TRUE
#   )
#
#   # Check if workbook was opened automatically
#   expect_true(file.exists(file.path(temp_dir, "Export.xlsx")))
#
#   # Remove temporary directory
#   unlink(temp_dir, recursive = TRUE)
# })
