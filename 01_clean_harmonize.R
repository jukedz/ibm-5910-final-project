################################################################################
# IBM 5910 Final Project: Cleaning and Harmonizing Police Recruit Applications
# Author: Julie Diaz
#
# Purpose: Read the raw application files from four California police
#          departments (Fresno, Sacramento, San Bernardino, Santa Ana), clean
#          each one, harmonize the variables, append them, and save one
#          analysis-ready CSV file.
#
# How to run: set your working directory to the folder that CONTAINS the
#             unzipped "data_final_project" folder, then run the whole script.
#             Output: police_applications_harmonized.csv (same folder)
################################################################################

library(tidyverse)
library(readxl)
library(lubridate)

data_dir <- "data_final_project"

# ------------------------------------------------------------------------------
# Helper functions used for every department
# ------------------------------------------------------------------------------

# Excel stores dates as the number of days since 1899-12-30. Some files were
# exported with dates in this "serial number" form, so this converts them into
# a proper date-time.
excel_serial_to_datetime <- function(x) {
  as_datetime(as.numeric(x) * 86400, origin = "1899-12-30", tz = "UTC")
}

# Keep only valid 5-digit US zip codes. ZIP+4 values ("92345-1234" or
# "923451234") keep their first 5 digits. Anything else becomes NA.
clean_zip <- function(x) {
  x <- str_remove_all(str_trim(as.character(x)), "[^0-9]")
  case_when(
    nchar(x) == 5 ~ x,
    nchar(x) == 9 ~ str_sub(x, 1, 5),
    TRUE ~ NA_character_
  )
}

# Harmonize sex into three values used by every department.
clean_sex <- function(x) {
  x <- str_to_lower(str_trim(x))
  case_when(
    x %in% c("m", "male") ~ "Male",
    x %in% c("f", "female") ~ "Female",
    TRUE ~ "Unknown"   # U, X, "Decline to State", and blanks
  )
}

# Harmonize ethnicity into a common set of categories. Each department uses
# different labels, so the raw text is matched on keywords. Order matters:
# "Two or more" and "Hispanic" are checked before single races.
clean_ethnicity <- function(x) {
  x <- str_to_lower(str_trim(x))
  case_when(
    is.na(x) ~ "Not Stated",
    str_detect(x, "two or more|two or \\+|twomore") ~ "Two or More Races",
    str_detect(x, "^hispanic") ~ "Hispanic or Latino",
    str_detect(x, "^white") ~ "White",
    str_detect(x, "^black") ~ "Black",
    str_detect(x, "^asian|filipino|hawaiian|hawpacif|pacific") ~ "Asian or Pacific Islander",
    str_detect(x, "american indian|amind") ~ "American Indian or Alaska Native",
    str_detect(x, "^mena$|^o$") ~ "Other",
    str_detect(x, "nspec|notspec") ~ "Not Stated",
    TRUE ~ "Not Stated"
  )
}

# ------------------------------------------------------------------------------
# 1. Fresno
#    One sheet. Dates are text such as "7/11/2023 12:37:39.000000 PM".
#    648 rows have no application date; these are hire records (they have a
#    date of hire instead) and cannot be placed in time, so they are dropped.
# ------------------------------------------------------------------------------
fresno <- read_excel(
  file.path(data_dir, "fresno", "POLICE_RECRUIT_REPORT_1_102924.xlsx"),
  col_types = "text"
) |>
  filter(!is.na(`DATE APPLIED`)) |>
  distinct() |>   # remove exact duplicate rows
  transmute(
    datetime_applied = mdy_hms(`DATE APPLIED`),
    department = "Fresno",
    sex_raw = GENDER,
    ethnicity_raw = RACE,
    zip_raw = `ZIP CODE`
  )

# ------------------------------------------------------------------------------
# 2. Sacramento
#    One sheet. Dates have no time of day (all midnight), so time is set to NA.
#    Three job-title spellings all refer to the police recruit position.
#    No applicant ID or timestamp exists, so identical rows cannot be shown to
#    be duplicates and are kept.
# ------------------------------------------------------------------------------
sacramento <- read_excel(
  file.path(data_dir, "sacramento", "applications",
            "Applicant Data _ Police Officer Recruits.xlsx"),
  col_types = c("date", "text", "text", "text", "text")
) |>
  filter(!is.na(`Application Received`)) |>
  transmute(
    datetime_applied = as_datetime(`Application Received`),
    department = "Sacramento",
    sex_raw = `Gender:`,
    ethnicity_raw = `Ethnic Origin:`,
    zip_raw = Zip,
    has_time = FALSE
  )

# ------------------------------------------------------------------------------
# 3. San Bernardino
#    Six workbooks (2019 to 2024), one sheet per month, each with a title row
#    above the real column names. Dates are stored as Excel serial numbers.
#    The same person can appear twice for the same job posting, so duplicates
#    are removed on Person ID + job number.
# ------------------------------------------------------------------------------
sb_files <- list.files(file.path(data_dir, "san_bernandino", "applications"),
                       pattern = "\\.xls$", full.names = TRUE)

read_sb_workbook <- function(path) {
  map_dfr(excel_sheets(path), function(sheet) {
    read_excel(path, sheet = sheet, skip = 1, col_types = "text")
  })
}

san_bernardino <- map_dfr(sb_files, read_sb_workbook) |>
  filter(!is.na(`Date Received`)) |>
  distinct(`Person ID`, `job number`, .keep_all = TRUE) |>
  transmute(
    datetime_applied = excel_serial_to_datetime(`Date Received`),
    department = "San Bernardino",
    sex_raw = Gender,
    ethnicity_raw = Ethnicity,
    zip_raw = Zip
  )

# ------------------------------------------------------------------------------
# 4. Santa Ana
#    One sheet with a title row above the column names. Dates are Excel serial
#    numbers that include the time of day.
# ------------------------------------------------------------------------------
santa_ana <- read_excel(
  file.path(data_dir, "santa_ana", "Copy of Applicants for Police Recruit 2016-2024.xlsx"),
  skip = 1, col_types = "text"
) |>
  filter(!is.na(`Date Received`)) |>
  distinct() |>
  transmute(
    datetime_applied = excel_serial_to_datetime(`Date Received`),
    department = "Santa Ana",
    sex_raw = Gender,
    ethnicity_raw = Ethnicity,
    zip_raw = `Zip Or Postal Code`
  )

# ------------------------------------------------------------------------------
# 5. Append and harmonize
# ------------------------------------------------------------------------------
applications <- bind_rows(fresno, sacramento, san_bernardino, santa_ana) |>
  mutate(
    has_time = replace_na(has_time, TRUE),
    # round to the nearest minute so times read as HH:MM
    datetime_applied = round_date(datetime_applied, unit = "minute"),
    date_applied = as_date(datetime_applied),
    year_month_applied = floor_date(date_applied, unit = "month"),
    time_applied = if_else(has_time, format(datetime_applied, "%H:%M"), NA_character_),
    sex = clean_sex(sex_raw),
    ethnicity = clean_ethnicity(ethnicity_raw),
    zipcode = clean_zip(zip_raw),

    # Analysis variables
    post_covid = date_applied >= ymd("2020-03-01"),
    period = if_else(post_covid, "Post-COVID", "Pre-COVID"),
    female = sex == "Female",
    # California zip codes run from 90001 to 96162
    california_zip = as.numeric(zipcode) >= 90001 & as.numeric(zipcode) <= 96162
  ) |>
  select(date_applied, year_month_applied, time_applied, department, sex,
         ethnicity, zipcode, period, post_covid, female, california_zip) |>
  arrange(department, date_applied, time_applied)

# ------------------------------------------------------------------------------
# 6. Quick checks, then save
# ------------------------------------------------------------------------------
count(applications, department)
count(applications, sex)
count(applications, ethnicity)
applications |>
  group_by(department) |>
  summarise(first = min(date_applied), last = max(date_applied))

write_csv(applications, "police_applications_harmonized.csv", na = "")
