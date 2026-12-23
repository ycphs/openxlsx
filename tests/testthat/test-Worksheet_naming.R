
context("Worksheet naming")

test_that("Worksheet names", {
  
  ### test for names without special character
  wb <- createWorkbook()
  sheetname <- "test"
  addWorksheet(wb, sheetname)
  
  expect_equal(sheetname,names(wb))
  
  ### test for names with &
  
  wb <- createWorkbook()
  sheetname <- "S&P 500"
  addWorksheet(wb, sheetname)
  
  expect_equal(sheetname,names(wb))
  expect_equal("S&amp;P 500",wb$sheet_names)
  ### test for names with <
  
  wb <- createWorkbook()
  sheetname <- "<24 h"
  addWorksheet(wb, sheetname)
  
  expect_equal(sheetname,names(wb))
  expect_equal("&lt;24 h",wb$sheet_names)
  ### test for names with >
  
  wb <- createWorkbook()
  sheetname <- ">24 h"
  addWorksheet(wb, sheetname)
  
  expect_equal(sheetname,names(wb))
  expect_equal("&gt;24 h",wb$sheet_names)
  
  ### test for names with "
  
  wb <- createWorkbook()
  sheetname <- 'test "A"'
  addWorksheet(wb, sheetname)
  
  expect_equal(sheetname,names(wb))
  expect_equal("test &quot;A&quot;",wb$sheet_names)
})

test_that("Special characters in sheet names survive loadWorkbook() (#544)", {
  sheet_names <- c("A & B < D > D", 'test "A"', "it's", "Data >>", "Größe & Co")

  wb <- createWorkbook()
  for (i in seq_along(sheet_names)) {
    addWorksheet(wb, sheet_names[i])
    writeData(wb, sheet = i, x = data.frame(x = i))
  }
  tf <- temp_xlsx()
  saveWorkbook(wb, tf, overwrite = TRUE)

  wb2 <- loadWorkbook(tf)
  expect_equal(wb2$sheet_names, wb$sheet_names)
  expect_equal(names(wb2), sheet_names)

  tf2 <- temp_xlsx()
  saveWorkbook(wb2, tf2, overwrite = TRUE)
  expect_equal(getSheetNames(tf2), sheet_names)
  for (i in seq_along(sheet_names)) {
    expect_equal(read.xlsx(tf2, sheet = sheet_names[i])$x, i)
  }

  unlink(c(tf, tf2))
})
