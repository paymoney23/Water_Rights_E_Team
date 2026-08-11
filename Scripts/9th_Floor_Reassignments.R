# PURPOSE:-----------------------------------------------

# Last Updated by Payman Alemi on 8/11/2026

# LOAD LIBRARIES---------------------------------------------------------------
library(dplyr)
library(readxl)
library(openxlsx2)
library(stringr)
library(officer)
library(flextable)
library(clipr)

# Function to Import SharePoint Files---

makeSharePointPath <- function(filePathFragment) {
  
  # Given 'filePathFragment' (most of the file path), write a complete path to the file
  
  # 'filePathFragment' should continue from the SharePoint drive onwards
  
  # Everything up to "WB-EXEC-14thFloorEmergencyTeam - E Team Documents" (inclusive)
  # will be already specified by this function
  
  # The rest of the path is needed as input
  
  system("whoami", intern = TRUE) %>%
    str_split("\\\\") %>%
    unlist() %>%
    tail(1) %>%
    paste0(
      "C:/Users/", .,
      "/Water Boards/WB-EXEC-14thFloorEmergencyTeam - E Team Documents/",
      filePathFragment
    )
}

# IMPORT DATA-------------------------------------------------------------------

excel_path <- makeSharePointPath(
  "E-Team Management/E- Team Materials/14th Floor In-Office Counts.xlsx"
)

relocation_assignments <- wb_to_df(
  file = excel_path,
  named_region = "Thu_Relocation"
)

# RUN CALCULATIONS -------------------------------------------------------------

# Filter relocation_assignments to include only staff--exclude the following values:
    print(unique(relocation_assignments$Staff))

 ## Group by Unit and count the staff per Unit
relocation_summary <- relocation_assignments %>%
  group_by(Unit) %>%
  count()  %>%
  arrange(desc(n))

print(relocation_summary)


# UNITS 

## Count unique sectors per unit
unit_sector_summary <- relocation_assignments %>%
  group_by(Unit) %>% # Replace 'unit' with your exact column name if different
  summarise(
    unique_sector_count = n_distinct(Relocation_Lane, na.rm = TRUE)
  )

# Filter to find units violating the rule (more than 1 unique sector)
units_with_multiple_sectors <- unit_sector_summary %>%
  filter(unique_sector_count > 1)
print(units_with_multiple_sectors)

# SUPES

 ## Count unique sectors per supervisor
supe_sector_summary <- relocation_assignments %>%
  group_by(Supervisor) %>%
  summarise(
    unique_sector_count = n_distinct(Relocation_Lane, na.rm = TRUE)
  )

## Filter to find sectors violating the rule (more than 1 unique sector)
supes_with_multiple_sectors <- supe_sector_summary %>%
  filter(unique_sector_count > 1)
print(supes_with_multiple_sectors)


# Create Capacity dataframe
capacity <- data.frame(
  Relocation_Lane = c("North Site", "South Site", "East Site", "West Site"),
  Lane_Limit = c(89, 77, 58, 53)
)

# Count staff per sector
sector_counts <- relocation_assignments %>%
  group_by(Relocation_Lane) %>%
  summarise(
    Lane_Count = n_distinct(Staff, na.rm = TRUE)
  )

# Combine sector_counts and capacity dataframes to allow comparison
Lane_Check <- inner_join(
  x = capacity,
  y = sector_counts,
  by = "Relocation_Lane"
)


# Create a Thursday table with just 4 columns:
  ##Staff, Supervisor, Unit, Relocation_Lane
Thursday_Relocation_Slim <- relocation_assignments %>% 
  select(Staff, Supervisor, Unit, Relocation_Lane) %>%
  filter(!is.na(Staff) & (!Staff %in% c("None", "Vacant", "VACANT", "Workspace", 
  "BD&H Branch", "3844-051", "Quiet Room"))) %>%
  arrange(Staff)

# Export Thursday table as an Excel workbook
 evac_path <- "OutputData/Thursday_Evac_Guide.xlsx"
 evac_path2 <- makeSharePointPath(
   "E-Team Management/E- Team Materials/Thursday_Evac_Guide.xlsx"
 )
 
 evac_wb <- createWorkbook()
 addWorksheet(wb = evac_wb,
              sheetName = "Thursday_Evac_Guide")
 
 writeDataTable(wb = evac_wb,
                sheet = "Thursday_Evac_Guide",
                x = Thursday_Relocation_Slim,
                table = "Thursday_Evac_Guide_Table",
                tableStyle = "TableStyleMedium9",
                startCol = 1,
                startRow = 1)
 
 saveWorkbook(wb = evac_wb,
              file = evac_path,
              overwrite = TRUE)
 
 saveWorkbook(wb = evac_wb,
              file = evac_path2,
              overwrite = TRUE)
 



