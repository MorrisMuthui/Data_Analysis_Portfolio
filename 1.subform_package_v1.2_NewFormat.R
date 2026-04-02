## Package Setup -----

rm(list = ls())


for (x in "pacman") {
  if (!is.element(x, installed.packages()[, 1]))
  {
    install.packages(x, repos = "https://cloud.r-project.org/")
  } else {
    print(paste(x, " library already installed"))
  }
}

pacman::p_load(
  "stringr",
  "haven",
  "readxl",
  "dplyr",
  "tidyr",
  "foreign",
  "dplyr",
  "purrr",
  "stringi",
  "forcats",
  "labelled",
  "openxlsx",
  "devtools",
  "data.table",
  "readr",
  "misty",
  "tidyverse",
  "table1"
) #  "reshape",  "splitstackshape",


## Working directory setup -----

setwd ("~/../Desktop/P&G/25-26 FY/South Africa/P&G SA Babycare BHT FY 25-26/Data/Wave 4/Internal")

file_path <-
  "Desktop/P&G/25-26 FY/South Africa/P&G SA Babycare BHT FY 25-26/Data/Wave 4/Internal"


sub_form_file_name <-  "GP_PG_SA_Baby Care_QR feb updated V2.xlsx"

output_file_name_sav_excel <- "GeoPoll_PG_Baby Care_Wave 4"

export_subform = TRUE

##Geopoll package dataPrep
# detach("package:dataPrep", unload = TRUE)
# install.packages("~/collections/R/dataPrep_0.0.0.9000.tar.gz", repos = NULL, type = "source")
# devtools::install("~/collections/R/dataPrep_0.0.0.9000.tar.gz")
# install.packages("../Script/dataPrep_0.0.0.9001.tar.gz", repos = NULL, type = "source")


library(dataPrep)


#Capture different paths where drive is different

if(file.exists(paste0("~/..", file_path))) {
  setwd(paste0("~/..", file_path))
}
if(file.exists(paste0("~/../..", file_path))) {
  setwd(paste0("~/../..", file_path))
}
if(file.exists(paste0("D:", file_path))) {
  setwd(paste0("D:", file_path))
}
if(file.exists(paste0("E:", file_path))) {
  setwd(paste0("E:", file_path))
}
if(file.exists(paste0("~/../..", file_path))) {
  setwd(paste0("~/../..", file_path))
}

getwd()




### OUTPUT :::: File Names -------
#---------------------------#

sav_file_name <- paste0(output_file_name_sav_excel,
                        "_",
                        format(Sys.time(), "%Y_%m_%d"),
                        ".sav")

excel_file_name <- paste0(output_file_name_sav_excel,
                          "_",
                          format(Sys.time(), "%Y_%m_%d"),
                          ".xlsx")


### INPUTS ::::Loading files -------
#---------------------------#


sub_form = read_excel(paste0("../Script/",
                             sub_form_file_name),
                      skip = 2)


#Read raw data ----

#Creating a list of excel files to read



list_of_files <-
  list.files("../Raw/",  pattern = ".csv", recursive = FALSE, full.names = TRUE)


list_of_files <- sort(list_of_files, decreasing = TRUE)

list_of_files_size <- ""

for(i in seq_along(list_of_files)){
  list_of_files_size[i] <- file.size(list_of_files[i])
}

list_of_files <- list_of_files[!as.numeric(list_of_files_size) <= 5152]


dt <- list_of_files %>%
  set_names(nm = list_of_files) %>% #giving names of file to variable
  map_dfr(
    readr::read_csv,
    #skip = 1,
    col_types = cols(.default = col_character()), #list( col_character() ) #"text" #,
    name_repair = make.unique ,
    .id = "mode"
  )


table(dt$mode)

dt <- dt %>%
  mutate(Country = case_when(
    str_detect(mode, "South Africa") ~ "South Africa",
    str_detect(mode, "21329949") ~ "South Africa",
    TRUE ~ NA_character_
  ))


table(dt$Country)

dt <- dt %>% 
  mutate_all(as.character)


colnames(dt)[colnames(dt) == "#Email"] <- "Enumerator Id"
colnames(dt)[colnames(dt) == "#UserId"] <- "UserId"
colnames(dt)[colnames(dt) == "#SurveyId"] <- "SurveyId"
colnames(dt)[colnames(dt) == "#FirstName"] <- "First Name"
colnames(dt)[colnames(dt) == "#LastName"] <- "Last Name"
colnames(dt)[colnames(dt) == "#IsOffline"] <- "Is Offline"
colnames(dt)[colnames(dt) == "#MobileNumber"] <- "Mobile Number"
colnames(dt)[colnames(dt) == "#Optin Date"] <- "OptIn Date"
colnames(dt)[colnames(dt) == "#NewTotalCaseDuration"] <- "New Total Case Duration"
colnames(dt)[colnames(dt) == "#SurveyCreatedDate"] <- "Survey Created Date"
colnames(dt)[colnames(dt) == "#UserPollStateId"] <- "UserPollStateId"
colnames(dt)[colnames(dt) == "#AppVersion"] <- "AppVersion"
colnames(dt)[colnames(dt) == "#SurveyCall"] <- "Survey Call"
colnames(dt)[colnames(dt) == "#SurveyState"] <- "Survey State"
colnames(dt)[colnames(dt) == "#FinalDisposition"] <- "FinalDisposition"
colnames(dt)[colnames(dt) == "#LocalCompletedDate"] <- "LocalCompletedDate"
colnames(dt)[colnames(dt) == "#LocalCreatedDateTime"] <- "LocalCreatedDateTime"
colnames(dt)[colnames(dt) == "#Rejected Reason"] <- "Rejected Reason"
colnames(dt)[colnames(dt) == "#Carrier"] <- "Carrier"
colnames(dt)[colnames(dt) == "#CallbackNotes"] <- "CallbackNotes"

colnames(dt) <- colnames(dt) %>% str_replace_all("Other \\[specify\\]\\_Other","Other [specify]_other")


#Removing duplicate surveyIDs
dt <- dt %>%
  distinct(SurveyId, .keep_all = TRUE)

### Dealing with blanks
dt[,] <- lapply(dt, function(x) {
  x[x %in% c("NA", "", NA)] <- "N/A"
  return(x)
})


# Matrix transformation --------------------------------------------------------

colnames(dt) <- colnames(dt) %>% str_replace_all("\\&amp\\;", "&")

colnames(dt) <- colnames(dt) %>% str_replace_all(":(\\s*\\w+|\\s*\\W+)", ": \\1") %>%  str_replace_all("\\s{2,}", " ")


### Renaming long variables.


# dt <- select(dt,-contains("Other Retailer Brand for example Tiny Tots/ Baby Things"))

select(dt,contains("Retailer")) %>% colnames()

### Fix

dt <- select(dt,-contains("UseOfEachPlatform (Other [specify]_other)"))

colnames(dt) <- colnames(dt) %>%
  str_replace_all("Retailer Brand.*", "Retailer Brand") %>%
  str_replace_all("Other Retailer Brands", "Retailer Brand") %>%
  str_replace_all("Other Retailer Brand", "Retailer Brand")

select(dt,contains("Retailer")) %>% colnames()



colnames(dt) <- colnames(dt) %>% str_replace_all("Pampers Baby dry  nappies","Pampers Baby dry nappies")
colnames(dt) <- colnames(dt) %>% str_replace_all("Huggies Extra Care  nappies","Huggies Extra Care nappies")
colnames(dt) <- colnames(dt) %>% str_replace_all("ValuePerception1 _","ValuePerception1_")
colnames(dt) <- colnames(dt) %>% str_replace_all("Nappy braai/Baby shower","Nappy Braais for partner")

colnames(dt) <- colnames(dt) %>% str_replace_all("YoungestChild Age","YoungestChildAge")

colnames(dt) <- colnames(dt) %>% str_replace_all("Cares for my baby's happy, healthy development","Cares for my baby's happy/ healthy development")

colnames(dt)[duplicated(colnames(dt))]

#Removing duplicate surveyIDs
dt <- dt %>%
  distinct(SurveyId, .keep_all = TRUE)


### Cleaning extra responses

# # dt <- dt %>%
# #   mutate(across(`Rating: Other`, ~if_else(!AidedBrandAwarenessFemcarePads_Other %in% c("Yes"),"N/A",.)))
# 
# ### ConsiderationPampers | ConsiderationHuggies correction
# dt$checkingAidedPampers <- if_else((dt$AidedBrandAwareness_Pampers == "Yes" & dt$PenetrationP4W_Pampers  == "Yes" )|(dt$AidedBrandAwareness_Pampers == "Yes" & dt$Consideration_Pampers == "Yes"),"Yes","")
# 
# dt$checkingAidedHuggies <- if_else((dt$AidedBrandAwareness_Huggies == "Yes" & dt$PenetrationP4W_Huggies  == "Yes" )|(dt$AidedBrandAwareness_Huggies == "Yes" & dt$Consideration_Huggies == "Yes"),"Yes","")
# 
# dt$checkingAidedCuddlers <- if_else((dt$AidedBrandAwareness_Cuddlers == "Yes" & dt$PenetrationP4W_Cuddlers  == "Yes" )|(dt$AidedBrandAwareness_Cuddlers == "Yes" & dt$Consideration_Cuddlers == "Yes"),"Yes","")
# 
# dt$checkingAidedLovies <- if_else((dt$AidedBrandAwareness_Lovies == "Yes" & dt$PenetrationP4W_Lovies  == "Yes" )|(dt$AidedBrandAwareness_Lovies == "Yes" & dt$Consideration_Lovies == "Yes"),"Yes","")
# 
# dt$checkingAidedClicksmadeforbaby <- if_else((dt$`AidedBrandAwareness_Clicks made 4 baby` == "Yes" & dt$`PenetrationP4W_Clicks made 4 baby` == "Yes" )|(dt$`AidedBrandAwareness_Clicks made 4 baby` == "Yes" & dt$`Consideration_Clicks made 4 baby`== "Yes"),"Yes","")
# 
# dt$checkingAidedRetailerBrand <- if_else((dt$`AidedBrandAwareness_Retailer Brand` == "Yes" & dt$`PenetrationP4W_Retailer Brand` == "Yes" )|(dt$`AidedBrandAwareness_Retailer Brand`== "Yes" & dt$`Consideration_Retailer Brand`== "Yes"),"Yes","")
# 
# 
# list_sata <- dt %>%
#   select(contains  (c("Rating: Retailer Brand","VFM: Retailer Brand"))) %>% colnames()
# dt <- dt %>%
#   mutate(across(list_sata, ~if_else(!checkingAidedRetailerBrand %in% c("Yes"),"",.)))
# 
# list_sata <- dt %>%
#   select(contains  (c("Rating: Huggies","VFM: Huggies"))) %>% colnames()
# dt <- dt %>%
#   mutate(across(list_sata, ~if_else(!checkingAidedHuggies %in% c("Yes"),"",.)))
# 
# list_sata <- dt %>%
#   select(contains  (c("Rating: Cuddlers","VFM: Cuddlers"))) %>% colnames()
# dt <- dt %>%
#   mutate(across(list_sata, ~if_else(!checkingAidedCuddlers %in% c("Yes"),"",.)))
# 
# dt <- select (dt, -contains("checking"))
# 
# 
# list_sata <- dt %>%
#   select(contains("ConsiderationPampers")) %>% colnames()
# dt <- dt %>%
#   mutate(across(list_sata, ~if_else(Consideration_Pampers %in% c("No","N/A"),"N/A",.)))
# 
# 
# list_sata <- dt %>%
#   select(contains("ConsiderationHuggies")) %>% colnames()
# dt <- dt %>%
#   mutate(across(list_sata, ~if_else(Consideration_Huggies %in% c("No","N/A"),"N/A",.)))
# 
# 
# ### Message correction
# 
# list_sata <- dt %>%
#   select(contains("MessageRecallHuggies_")) %>% colnames()
# dt <- dt %>%
#   mutate(across(list_sata, ~if_else(`Seen2021_08_24_HUGGIESAdvertOnTV1` %in% c("No","N/A"),"N/A",.)))
# 
# 
# list_sata <- dt %>%
#   select(contains("MessageRecallHuggies4_")) %>% colnames()
# dt <- dt %>%
#   mutate(across(list_sata, ~if_else(`Seen2024_01_20_HUGGIESAdvertOnTV4` %in% c("No","N/A"),"N/A",.)))
# 
# 
# list_sata <- dt %>%
#   select(contains("MessageRecallPampers_")) %>% colnames()
# dt <- dt %>%
#   mutate(across(list_sata, ~if_else(`SeenPampers_GoldleafCopyAdvertOnTV4` %in% c("No","N/A"),"N/A",.)))
# 
# 
# list_sata <- dt %>%
#   select(contains("MessageRecallPampers5_")) %>% colnames()
# dt <- dt %>%
#   mutate(across(list_sata, ~if_else(`SeenPampersPantsWildChildCopyOnTV5` %in% c("No","N/A"),"N/A",.)))
# 
# 
# list_sata <- dt %>%
#   select(contains("MessageRecallLovies6_")) %>% colnames()
# 
# dt <- dt %>%
#   mutate(across(list_sata, ~if_else(`SeenLoviesCopyOnTV6` %in% c("No","N/A"),"N/A",.)))


# # Changing Equity Attribute answer options to Yes/No ---------------------------
# 
# list_all <- colnames(select(dt,contains("EquityAttributes:")))
# 
# 
# for(j in seq_along(list_all)){
#   dt[[list_all[j]]][dt[[list_all[j]]] != "N/A"] <- "Yes"
#   dt[[list_all[j]]][dt[[list_all[j]]] %in% c("N/A",NA)]  <- "No"
# }

plyr::count(dt$`EquityAttributes: Is a brand I can trust_Pampers`)

plyr::count(dt$`EquityAttributes: Is a brand I can trust_Cuddlers`)


# colnames(dt) <- colnames(dt) %>% str_replace_all(": ","_")

drop_case <- c("UPS5931383578250494082","UPS-1675164243035834876")


dt <- dt %>% 
  filter(!SurveyId %in% drop_case)

dt <- select(dt,-contains("TOM+ALLTOM"),-contains("Nappy Braais for partner_Baby shower for yourself"))

colnames(dt) <- colnames(dt) %>% str_replace_all("Admin1-EN-South Africa","Location")


dt <- dt %>%
  mutate(across(everything(),
                ~ str_remove_all(.,"\\|.*")))


dt <- dt %>%
  mutate(across(everything(), ~str_replace_all(., "#[0-9+] choice","Choice")))
dt <- dt %>%
  mutate(across(everything(), ~str_replace_all(., "Voted #1 s","S")))


dt <- dt %>%
  mutate(across(everything(), ~str_replace_all(., "5 = Good Value for Money","5=Good Value for Money")))
dt <- dt %>%
  mutate(across(everything(), ~str_replace_all(., "5 = Value for Money","5=Good Value for Money")))
dt <- dt %>%
  mutate(across(everything(), ~str_replace_all(., "1 = Poor Value for Money","1=Poor Value for Money")))
dt <- dt %>%
  mutate(across(everything(), ~str_replace_all(., "1 = Value for Money","1=Poor Value for Money")))


dt <- dt %>%
  mutate(across(everything(), ~str_replace_all(., "1 = Terrible","1=Terrible")))
dt <- dt %>%
  mutate(across(everything(), ~str_replace_all(., "10 = Perfect","10=Perfect")))



dt <- dt %>%
  mutate(across(everything(), ~str_replace_all(., "KwaZulu-Natal","KwaZulu Natal")))


dt <- dt %>%
  mutate(across(everything(), ~str_replace_all(., "Pampers Ultra skin comfort  pants","Pampers Ultra skin comfort pants")))



# Corrections in data ----------------------------------------------------------

func_merge_drop_dup_var <- function(data_set_name ,keep_var, drop_var){
  
  temp_data <- data_set_name
  
  if(!keep_var %in% colnames(temp_data)){
    
    temp_data[[keep_var]] <- ""
    
  }
  
  
  temp_data[[keep_var]][temp_data[[keep_var]] %in% c("N/A",NA,"","No")] <- temp_data[[drop_var]][temp_data[[keep_var]] %in% c("N/A",NA,"","No")]
  
  temp_data[[drop_var]] <- NULL
  
  return(temp_data)
  
  
}

## Equity attributes

# dt <- func_merge_drop_dup_var(dt,"PenetrationClicksSubBrandsP4W_Clicks made 4 baby","PenetrationClicksSubBrandsP4W_Clicks Nappies")

# Corrections in data ----------------------------------------------------------

dt$PenetrationMostP3M  <- dt$PenetrationMostP3M   %>% str_replace_all("Other Retailer Brand for example Tiny Tots/ Baby Things...","Retailer Brand")
dt$PenetrationMostP3M  <- dt$PenetrationMostP3M   %>% str_replace_all("Other Retailer Brands","Retailer Brand")



colnames(dt) <- gsub("_Other Retailer Brand$", "_Retailer Brand", colnames(dt))


colnames(dt) <- gsub("_I'm using Pants for potty training", "_I am using Pants for potty training", colnames(dt))

# names(dt) <- gsub("EquityAttributes:", "EquityAttributes: ", names(dt), fixed = TRUE)


# dt$City <- NULL
# 
# ### Renaming using str_replace
# 
# colnames(dt) <- colnames(dt) %>% str_replace_all("What\\'sNeeded","WhatsNeeded")
# 
# colnames(dt) <- colnames(dt) %>% str_replace_all("City\\.1","City")
# 
# ### Drop extra variables in Loop & Merge.
# 
# table(dt$InPersonOrPhone)
# 
# dt$InPersonOrPhone  <- NULL



### Subform Check -------
#---------------------------#

str(sub_form)

#Working on the various subform iterations

code_working_list <- func_subform()

code_working <- code_working_list$code_working
code_working3 <- code_working_list$code_working3


code_db_values <- tibble::tibble(QNumber = NA,
                                 QName = c("UserId","mode","Enumerator Id","First Name",
                                           "Last Name","UserPollStateId","SurveyId",
                                           "User Created Date","Survey State","Carrier", "Gender.db","Age.db",
                                           "YearOfBirth","LSM","Latitude","Longitude","Country",
                                           "ADM1.db","ADM2","City.db","question Type","Survey Created Date",
                                           "OptIn Date",
                                           "Survey Call","Recording State","Resumed From Call Back",
                                           "Front End Duration","Survey Content Duration","Total Case Duration"))


code_working4 <- code_db_values %>%
  bind_rows(code_working3)



if(export_subform){
  
  writexl::write_xlsx(code_working4, "../Script/subform_questions_v2.xlsx")
  
}

table(dt$`Survey State`)

#-------


## RAW DATA : Manipulation -----

# Test function values here -----
dt0 <- dt


#Correcting loop and Merge evoked from OE SATA ---

# yy_check <- code_working4$QName[code_working4$QName %>% str_detect("Activity")]
# xx_check <- dt %>% select(contains("Activity")) %>% colnames()
# zz_check <- xx_check[!xx_check %in% yy_check]
# 
# 
# dt <- dt %>% 
#   unite(`Activity (Other [specify])`, zz_check, sep = "") %>% 
#   mutate(`Activity (Other [specify])` = str_remove_all(`Activity (Other [specify])`,
#                                                       "(N\\/A)|(NA){1,}"))


if ("Gender.1" %in% colnames(dt)) {
  dt <- dt %>%
    rename(Gender.db = "Gender", Gender = "Gender.1")
}

if ("Age.1" %in% colnames(dt)) {
  dt <- dt %>%
    rename(Age.db = "Age", Age = "Age.1")
}

if ("Country.1" %in% colnames(dt)) {
  dt <- dt %>%
    rename(Country.db = "Country", Country = "Country.1")
}

if ("ADM1.1" %in% colnames(dt)) {
  dt <- dt %>%
    rename(ADM1.db = "ADM1", ADM1 = "ADM1.1")
}


if ("City.1" %in% colnames(dt)) {
  dt <- dt %>%
    rename(City.db = "City", City = "City.1")
}


dt <- dt %>%
  select(-contains("_Note"))


# %>%
# select(
#   -c(
#     "Enumerator Id":"Last Name",
#     "Mobile Number":"User Created Date",
#     "Latitude":"Longitude",
#     "Survey Call":"Total Case Duration")
# )

# Dealing with hyphen special characters
colnames(dt) <- colnames(dt) %>%
  str_replace_all("\\u2019", "'") %>%
  str_replace_all("\\u2019","'") %>%
  str_remove_all("amp;")


dt <- dt %>%
  mutate(across(everything(), ~str_replace_all(., "\\u2019","'"))) %>%
  mutate(across(everything(), ~str_remove(., "amp;")))


# Opt In Date transformations --------------------------------------------------

dt$`OptIn Date`<- substr(dt$`OptIn Date`,1,10)

# Adding Survey Start time -----------------------------------------------------

dt$StartTime <- dt$`OptIn Date`

dt$StartTime <- data.table::as.ITime(dt$StartTime)

# Convert OptIn Date to correct date format ------------------------------------

dt$`OptIn Date`<- substr(dt$`OptIn Date`,1,10)

#table(dt$OptInDate)
table(dt$`OptIn Date`)

# Adding Survey Date variable --------------------------------------------------

dt$`Survey Date` <- dt$`OptIn Date`

table(dt$`Survey Date`)
table(dt$`Survey State`)

# Converting Total Case Duration to seconds ------------------------------------

# dt$`Sec New Total Case Duration` <- lubridate::hms(dt$`New Total Case Duration`)
# 
# dt$`Sec New Total Case Duration` <- lubridate::period_to_seconds(dt$`Sec New Total Case Duration`)
# 
# # Calculating End Time ---------------------------------------------------------
# 
# dt$EndTime <- as.POSIXct(dt$StartTime,format='%H:%M:%S') + lubridate::hms(dt$`New Total Case Duration`)
# 
# dt$EndTime <- data.table::as.ITime(dt$EndTime)
# 
# dt$`New Total Case Duration` <- NULL
# 
# dt <- dplyr::rename(dt,"New Total Case Duration"="Sec New Total Case Duration")
# 
# dt$`New Total Case Duration` <- as.character(dt$`New Total Case Duration`)
dt$StartTime <- as.character(dt$StartTime)
dt$`Survey Date` <- as.character(dt$`Survey Date`)



# dt$`EndTime` <- as.character(dt$`EndTime`)

dt_full_order <- code_working4$QName %>%
  purrr::map_dfc(setNames, object = list(character()))

table(colnames(dt) %in% colnames(dt_full_order))
colnames(dt)[!colnames(dt) %in% colnames(dt_full_order)]


dt0_backup <- dt

dt <- dt_full_order %>%
  bind_rows(dt0_backup)

dt <- dt %>%
  # select(
  #   -c("Optin":"Disconnected",
  #      "Agree":"Refusal",
  #     "UserId":"mode",
  #     "Front End Duration":"Total Case Duration",
  #     "Enumerator Id":"Last Name",
  #     "User Created Date":"Survey Created Date",
  #     "UserPollStateId","Recording State":"New Total Case Duration")
  # )
  


  select(-any_of(c("App Version","UserPollStateId",
                   "User Created Date","Survey State","Carrier","Gender.db","Age.db",
                   "YearOfBirth","LSM","Latitude","Longitude","ADM1.db","ADM2","City.db","question Type",
                   "Survey Created Date","Recording State",
                   "Resumed From Call Back","Front End Duration","Survey Content Duration"))) #"First Name","Last Name",,"New Total Case Duration","Total Case Duration"



# 
# 
# #AMD3 correction----
# 
# list_of_adm3 <- dt %>% select(matches("ADM3_")) %>% colnames()
# 
# dt <- dt %>% 
#   unite(`ADM3`, list_of_adm3, sep = "|", remove = TRUE, na.rm = TRUE) %>% 
#   mutate(`ADM3` = str_replace_all(`ADM3`, "(NA\\|)*","")) %>% 
#   mutate(`ADM3` = str_replace_all(`ADM3`, "(N\\/A\\|)*","")) %>% 
#   mutate(`ADM3` = str_replace_all(`ADM3`, "(\\|N\\/A)$",""))

# 



######


dt <- dt %>%
  select(SurveyId, everything())



## Converstion Function -----


## LIST OF VARIABLES ------

#subform edits

code_working <- code_working %>% 
  mutate(QType = str_replace(QType, "Open Ended-Select All That Apply",
                             "Select All That Apply"))



dt1 <- dt

# dt1 <- dt1 %>%
#   filter(!SurveyId %in% drop_cases1$SurveyId)

# dt1 <- convert_to_factor(var_name = "Refusal_Why", data_name = dt)

open_ended_single_choice <- code_working %>%
  filter(QType == 'Open Ended-Single Choice') %>%
  pull(QName)

single_choice <- code_working4 %>%
  filter(QType == 'Single Choice') %>%
  pull(QName)

sata_rating <- code_working %>%
  filter(QType == "Select All That Apply Rating") %>%
  pull(QName)

open_ended <- code_working %>%
  filter(QType == 'Open Ended') %>%
  pull(QName)

range_open_end <- code_working %>%
  filter(QType == 'Range') %>%
  pull(QName)

Open_Ended_sata <- code_working %>%
  filter(QType == 'Open Ended-Select All That Apply') %>%
  pull(QName)

sata <- code_working %>%
  filter(QType %in% c('Select All That Apply')) %>%
  pull(QName)

matrix_qtype <- code_working %>%
  filter(QType == 'MatrixTable') %>%
  pull(QName)


matrix_qtype <- matrix_qtype[!matrix_qtype %in% c("EquityAttributes","Rating","VFM")]


## Loops for conversion ----

for (i in seq_along(single_choice)) {
  #print(single_choice[i])
  dt1 <- func_factor_conversion(var_name = single_choice[i],
                                data_name = dt1,
                                question_type = "Single Choice")
}


for (i in seq_along(open_ended_single_choice)) {
  #print(open_ended_single_choice[i])
  dt1 <- func_factor_conversion(var_name = open_ended_single_choice[i],
                                data_name = dt1,
                                question_type = 'Open Ended-Single Choice')
}

for (i in seq_along(Open_Ended_sata)) {
  #print(Open_Ended_sata[i])
  dt1 <- func_factor_conversion(var_name = Open_Ended_sata[i],
                                data_name = dt1,
                                question_type = "Open Ended-Select All That Apply")
}

for (i in seq_along(sata_rating)) {
  dt1 <- func_factor_conversion(var_name = sata_rating[i],
                                data_name = dt1,
                                question_type = "Select All That Apply Rating")
}

for (i in seq_along(sata)) {
  dt1 <- func_factor_conversion(var_name = sata[i],
                                data_name = dt1,
                                question_type = "Select All That Apply")
}

for (i in seq_along(matrix_qtype)) {
  dt1 <- func_factor_conversion(var_name = matrix_qtype[i],
                                data_name = dt1,
                                question_type = "MatrixTable")
}

# # select(dt1,contains("EquityAttributes"))
# 
# dt1_V2 <- dt1 %>% select(-any_of(c(colnames(dt1_empty))))
# 
# 
# length(dt1)
# length(dt1) - length(dt1_V2)
# length(dt1_V2)
# 
# dt1 <- dt1_V2
# 
# 
# 
# list_attribute <- dt1 %>% 
#   select(contains("EquityAttributes")) %>% 
#   colnames()
# 
# 
# for (i in seq_along(list_attribute)) {
#   
#   #print(list_attribute[i])
#   
#   if (list_attribute[i] %in% colnames(dt1)) {
#     dt1[[list_attribute[i]]] <- factor(dt1[[list_attribute[i]]], 
#                                                levels = c("Yes", "No"))
#   }
#   if (!list_attribute[i] %in% colnames(dt1)) {
#     dt1[list_attribute[i]] <- as.character(NA)
#     dt1[list_attribute[i]] <- factor(dt1[[list_attribute[i]]], 
#                                              levels = c("Yes", "No"))
#   }
# }


# Drop misplaced equity attributes variables -----------------------------------

# dt1 <- select(dt1,-c("EquityAttributes: Is recommended by moms"))



### Correcting failed logic for some cases at P4W and Consideration

brands <- c("Pampers","Huggies","Cuddlers","Lovies","Clicks made 4 baby","Dischem Baby Things","Retailer Brand")

for (i in brands) {
  brandaware <- paste0("AidedBrandAwareness_", i)
  penetrationp4w   <- paste0("PenetrationP4W_", i)
  consideration   <- paste0("Consideration_", i)
  
  dt1[[brandaware]][dt1[[penetrationp4w]] == "Yes" & dt1[[brandaware]] != "Yes"] <- "Yes"
  dt1[[brandaware]][dt1[[consideration]] == "Yes" & dt1[[brandaware]] != "Yes"] <- "Yes"
}


# Creating consideration set ---------------------------------------------------

#select(dt1,contains("Consideration_")) %>% colnames()

list_P3M <- colnames(select(dt1,contains("PenetrationP3M_")))

for(j in seq_along(list_P3M)){
  con_var <- str_replace_all(list_P3M [j],"PenetrationP3M_","Consideration_")
  con_set_var <- str_replace_all(list_P3M[j],"PenetrationP3M_","ConsiderationSet_")
  
  dt1[[con_set_var]] <- if_else(dt1[[con_var]] == "Yes" | dt1[[list_P3M[j]]] == "Yes","Yes","No")
  dt1[[con_set_var]] <- if_else(dt1[[con_var]] == "N/A" & dt1[[list_P3M[j]]] == "N/A","N/A", dt1[[con_set_var]])
}


colnames(select(dt1,contains("ConsiderationSet_")))

plyr::count(dt1$ConsiderationSet_Cuddlers)

plyr::count(dt1$ConsiderationSet_Pampers)


select(dt1,"SurveyId",contains("ConsiderationSet")) %>% writexl::write_xlsx("ConsiderationSet_Ajusted.xlsx")

### Fixes
dt1$`VFM: Pampers`[dt1$`VFM: Pampers` %in% c("10=Perfect")] <- "5=Good value for money"
dt1$`VFM: Pampers`[dt1$`VFM: Pampers` %in% c("9=9")] <- "5=Good value for money"
dt1$`VFM: Pampers`[dt1$`VFM: Pampers` %in% c("7=7")] <- "5=Good value for money"
dt1$`VFM: Huggies`[dt1$`VFM: Huggies` %in% c("10=Perfect")] <- "5=Good value for money"
dt1$`VFM: Huggies`[dt1$`VFM: Huggies` %in% c("9=9")] <- "5=Good value for money"
dt1$`VFM: Huggies`[dt1$`VFM: Huggies` %in% c("7=7")] <- "5=Good value for money"
dt1$`VFM: Huggies`[dt1$`VFM: Huggies` %in% c("8=8")] <- "5=Good value for money"

dt1$`VFM: Cuddlers`[dt1$`VFM: Cuddlers` %in% c("10=Perfect")] <- "5=Good value for money"
dt1$`VFM: Cuddlers`[dt1$`VFM: Cuddlers` %in% c("8=8")] <- "5=Good value for money"
dt1$`VFM: Lovies`[dt1$`VFM: Lovies` %in% c("9=9")] <- "5=Good value for money"

dt1$`VFM: Dischem Baby Things`[dt1$`VFM: Dischem Baby Things` %in% c("10=Perfect")] <- "5=Good value for money"

### Drop extra variables
dt1 <- select(dt1,-contains("Rating: Other Retailer Brands e.g. Tiny Tots"))


## Logic check -------

source("../Script/1.2 Logic check.R")


 dt2 <- dt1 %>%
   filter(!SurveyId %in% drop_cases1$SurveyId)
 

 # Drop variables with blanks all through ---------------------------------------
 
 dt2_empty  <- Filter(function(x) (all(x %in% c("",NA,"N/A"))),dt2)
 
 colnames(dt2_empty)
 
 colnames(dt2_empty) %>% write.csv("Empty_Columns.csv")
 
 dt2_V2 <- dt1 %>% select(-any_of(c(colnames(dt2_empty))))


 length(dt2)
 length(dt2) - length(dt2_V2)
 length(dt2_V2)

 dt2 <- dt2_V2
 
# Str_replace to match previous waves ------------------------------------------
 
colnames(dt2) <- str_replace_all (colnames(dt2), "\\[|\\]","")
colnames(dt2) <- str_replace_all (colnames(dt2), ": ","_")
colnames(dt2) <- str_replace_all (colnames(dt2), ":","_")
 
colnames(dt2) <- colnames(dt2) %>%  str_replace_all("\\&amp\\;","&")


# Equity Attributes ------------------------------------------------------------

brand_list <- data.table (brand = c("Pampers","Huggies","Cuddlers","Lovies","Clicks made 4 baby","Dischem Baby Things","Retailer Brand","None"))

brand_list$number <- 1:nrow(brand_list)

attr_list <- data.table(attr = c("Is a brand I can trust","Provides the best protection for my baby's skin","Helps keep my baby dry even overnight","Provides the best leakage protection","Cares for my baby's happy/ healthy development","Provides the most comfortable fit for my baby","Has the most delightful and cute designs","Is environmentally friendly","Is recommended by experts","Is recommended by moms"))

attr_list$number <- 1:nrow(attr_list)

list_order <- which(colnames(dt2) %>% str_detect("EquityAttributes_") == "TRUE")


dt_x1 <- select(dt2, -list_order)
var_sort <- data.table::data.table(var = colnames(select(dt2, list_order)))

var_sort$brand <- var_sort$var %>% str_replace_all("EquityAttributes_(\\w|\\W){1,}\\_","")

var_sort <- left_join(var_sort, brand_list , by = "brand")

var_sort$attr <- var_sort$var %>% str_remove_all("(EquityAttributes\\_)|(\\_(\\w|\\W){1,})$")

var_sort <- left_join(var_sort,attr_list,by = "attr")

var_sort$number.y <- as.numeric(var_sort$number.y)

var_sort$number.x <- as.numeric(var_sort$number.x)

var_sort <- arrange(var_sort,number.y,number.x)


dt2 <- dplyr::select(dt2,colnames(dt2)[1]:colnames(dt2)[list_order[1]-1],colnames(dt2)[(list_order[1]:list_order[length(list_order)])[!list_order[1]:list_order[length(list_order)] %in% list_order]],var_sort[["var"]],colnames(dt2)[list_order[length(list_order)]+1]:colnames(dt2)[ncol(dt2)])

colnames(select(dt2,contains("EquityAttributes_")))


 # Drop Database variables -----------------------------------------------------
 
#write.xlsx(dt2,"Sample_dt2.xlsx")

dt2 <- select(dt2,-any_of(c("mode","OptIn Date","StartTime","Total Case Duration",
                        "New Total Case Duration","Mobile Number",
                        "Survey Date","JoinMessage","Mobile Number","Total Case Duration","New Total Case Duration",
                        "Resumed From Call Back V2","Case Duration",
                        "Survey Call","Optin","Ineligible",
                        "Enumerator Id","First Name","Last Name","CloseOutCredit",
                        "BlacklistMessage","AppVersion","Is Offline",
                        "LocalCompletedDate","LocalCreatedDateTime",
                        "Rejected Reason","Enumerator Id","First Name",
                        "CallbackNotes")))

write.csv(colnames(dt2),"column_names_check.csv")
 
 
 # Checking for duplicates and removing them -----------------------------------
 
 dt2[ duplicated(dt2$UserId) ,c("SurveyId")]
 
 dt2[ duplicated(dt2$UserId) ,c("SurveyId")] %>% openxlsx::write.xlsx("duplicated.xlsx",overwrite = T)
 
 dt3 <- distinct(dt2, UserId, .keep_all = TRUE)
 
 # CALCULATING AGE AND AGE GROUP ------------------------------------------------
 
 dt3$BirthYear <- as.numeric(dt3$BirthYear)
 
 table(dt3$BirthYear)
 
 dt3$Age.1 <- dt3$BirthYear
 
 dt3$`Age Group` <- case_when(dt3$Age.1 >= 18 & dt3$Age.1 <=24 ~ "18-24",
                              dt3$Age.1 >= 25 & dt3$Age.1 <=34 ~ "25-34",
                              dt3$Age.1 >= 35 & dt3$Age.1 <=40 ~ "35-40")
 
 
 table(dt3$`Age Group`)
 
 ### Rating/VFM replacements
 
 dt3 <- dt3 %>%
   mutate(across(starts_with("VFM_"), ~str_replace_all(., "=Good value for money|=Poor value for money", "")))
 
 dt3 <- dt3 %>%
   mutate(across(starts_with("Rating_"), ~str_replace_all(., "= Perfect|=Perfect", "")))
 
 dt3 <- dt3 %>% mutate_all(~ gsub("(\\d+)=\\1", "\\1", .))


# Relocate after/before --------------------------------------------------------
 
 # dt3 <- dt3 %>%  dplyr::relocate(contains("EquityAttributes"), .after = "VFM_Dischem Baby Things")
 dt3 <- dt3 %>%  dplyr::relocate(c("Age Group","Age.1"), .before = "BirthYear")
 dt3 <- dt3 %>%  dplyr::relocate(contains("ConsiderationSet"), .before = "Consideration_None")
 
 ### Drop Equity attributes with None
 dt3 <- dt3 %>% select(-matches("^EquityAttributes_.*_None$"))
 
 # Writing data before coding ---------------------------------------------------
 
 writexl::write_xlsx(dt,"../Internal/GP_PG_SA_Baby Care_Feb'2026-Data-2026-03-07-raw.xlsx")
 
 writexl::write_xlsx(dt3,"../Internal/GP_PG_SA_Baby Care_Feb'2026-Data-2026-03-07.xlsx")
 
 # Brands coding file -----------------------------------------------------------
 
 oedata <- select(dt3,"SurveyId",contains("TOM"),contains("BrandinAdvert_"),contains("ValuePerceptionNEW"))
 
 oedatav2 <- splitstackshape::cSplit(oedata, splitCols = c(colnames(select(oedata,-contains("SurveyId")))), sep = ",", type.convert = "character")
 
 
 oedatav3 <- reshape2::melt(oedatav2, id = c("SurveyId"))
 
 
 oedatav4 <- oedatav3[!duplicated(oedatav3$value),]
 
 oedatav5 <- select(oedatav4,"value")
 
 oedatav5 <- subset(oedatav5,!oedatav5$value %in% c("NA",NA,""))
 
 
 # Lineups Brands ---------------------------------------------------------------
 
 oedatalineup <- select(dt3,"SurveyId",contains("UnaidedBrandAwareness-TOM+LineUps"))
 
 oedatalineupv2 <- splitstackshape::cSplit(oedatalineup, splitCols = c(colnames(select(oedatalineup,-contains("SurveyId")))), sep = ",", type.convert = "character")
 
 
 oedatalineupv3 <- reshape2::melt(oedatalineupv2, id = c("SurveyId"))
 
 
 oedatalineupv4 <- oedatalineupv3[!duplicated(oedatalineupv3$value),]
 
 oedatalineupv5 <- select(oedatalineupv4,"value")
 
 oedatalineupv5 <- subset(oedatalineupv5,!oedatalineupv5$value %in% c("NA",NA,""))
 
 # Put each variable in seperate tabs -------------------------------------------
 
 ### Unaided Brand Awareness TOM
 dttoma <- select(dt3,"SurveyId","UnaidedBrandAwareness-TOM+ALL")
 
 dttoma$TOMASplit <- dttoma$`UnaidedBrandAwareness-TOM+ALL`
 
 #dttoma2 <- splitstackshape::cSplit(dttoma, splitCols = "TOMASplit", sep = ",",type.convert = "character")
 dttoma2 <- splitstackshape::cSplit(dttoma, splitCols = "TOMASplit", sep = ",|:", type.convert = "character")
 
 
 ### UnaidedBrand Awareness TOM LineUps
 dttomlineups <- select(dt3,"SurveyId","UnaidedBrandAwareness-TOM+LineUps")
 
 dttomlineups$TOMLineUpsSplit <- dttomlineups$`UnaidedBrandAwareness-TOM+LineUps`
 
 dttomlineups2 <- splitstackshape::cSplit(dttomlineups, splitCols = "TOMLineUpsSplit", sep = ",",type.convert = "character")
 
 
 ### ValuePerceptionNEW
 dtvalueperceptionnew <- select(dt3,"SurveyId","ValuePerceptionNEW")
 
 dtvalueperceptionnew$TOMLineUpsSplit <- dtvalueperceptionnew$`ValuePerceptionNEW`
 
 dtvalueperceptionnew2 <- splitstackshape::cSplit(dtvalueperceptionnew, splitCols = "TOMLineUpsSplit", sep = ",",type.convert = "character")
 
 # UseOfEachPlatform -----------------------------------------------------------
 
 useofeachplatform <- select(dt3,"SurveyId",contains("UseOfEachPlatform"))
 
 useofeachplatformv2 <- select(useofeachplatform,"SurveyId",contains("Other specify_other"))
 
 useofeachplatformv3 <- reshape2::melt(useofeachplatformv2, id = c("SurveyId"))
 
 
 useofeachplatformv4 <- useofeachplatformv3[!duplicated(useofeachplatformv3$value),]
 
 useofeachplatformv5 <- select(useofeachplatformv4,"value")
 
 useofeachplatformv5 <- subset(useofeachplatformv5,!useofeachplatformv5$value %in% c("NA",NA,""))
 
 # ValuePerceptionFeatures -----------------------------------------------------------
 
 ValuePerceptionFeatures <- select(dt3,"SurveyId",contains("ValuePerceptionFeatures"))
 
 ValuePerceptionFeaturesv4 <- ValuePerceptionFeatures[!duplicated(ValuePerceptionFeatures$ValuePerceptionFeatures),]
 
 ValuePerceptionFeaturesv5 <- select(ValuePerceptionFeaturesv4,"ValuePerceptionFeatures")
 
 ValuePerceptionFeaturesv5 <- subset(ValuePerceptionFeaturesv5,!ValuePerceptionFeaturesv5$ValuePerceptionFeatures %in% c("NA",NA,"N/A",""))

 # PampersPremiumRecall --------------------------------------------------------
 
 PampersPremiumRecall <- select(dt3,"SurveyId",contains("PampersPremiumRecall"))
 
 PampersPremiumRecallv4 <- PampersPremiumRecall[!duplicated(PampersPremiumRecall$PampersPremiumRecall),]
 
 PampersPremiumRecallv5 <- select(PampersPremiumRecallv4,"PampersPremiumRecall")
 
 PampersPremiumRecallv5 <- subset(PampersPremiumRecallv5,!PampersPremiumRecallv5$PampersPremiumRecall %in% c("NA",NA,"N/A",""))
 
 # PantsIncidenceBrands --------------------------------------------------------
 
 PantsIncidenceBrands <- select(dt3,"SurveyId",contains("PantsIncidenceBrands"))
 
 PantsIncidenceBrandsv4 <- PantsIncidenceBrands[!duplicated(PantsIncidenceBrands$PantsIncidenceBrands),]
 
 PantsIncidenceBrandsv5 <- select(PantsIncidenceBrandsv4,"PantsIncidenceBrands")
 
 PantsIncidenceBrandsv5 <- subset(PantsIncidenceBrandsv5,!PantsIncidenceBrandsv5$PantsIncidenceBrands %in% c("NA",NA,"N/A",""))
 
 # Payforcurrentbrand ----------------------------------------------------------
 
 Payforcurrentbrand <- select(dt3,"SurveyId",contains("Payforcurrentbrand"))
 
 Payforcurrentbrandv4 <- Payforcurrentbrand[!duplicated(Payforcurrentbrand$Payforcurrentbrand),]
 
 Payforcurrentbrandv5 <- select(Payforcurrentbrandv4,"Payforcurrentbrand")
 
 Payforcurrentbrandv5 <- subset(Payforcurrentbrandv5,!Payforcurrentbrandv5$Payforcurrentbrand %in% c("NA",NA,"N/A",""))
 
 # PampersKOLrecall ------------------------------------------------------------
 
 PampersKOLrecall <- select(dt3,"SurveyId",contains("PampersKOLrecall"))
 
 PampersKOLrecallv4 <- PampersKOLrecall[!duplicated(PampersKOLrecall$PampersKOLrecall),]
 
 PampersKOLrecallv5 <- select(PampersKOLrecallv4,"PampersKOLrecall")
 
 PampersKOLrecallv5 <- subset(PampersKOLrecallv5,!PampersKOLrecallv5$PampersKOLrecall %in% c("NA",NA,"N/A",""))

 ### Writing Open Ended data in one file.
 
 list_oe <- list("Brands_Coding" = oedatav5,"TOMA" = dttoma2,"BrandsLineups"=oedatalineupv5,"TOMLineUps" = dttomlineups2,"ValuePerceptionNEW"=dtvalueperceptionnew2,"ValuePerceptionFeatures"=ValuePerceptionFeaturesv5,"PampersPremiumRecall"=PampersPremiumRecallv5,"PantsIncidenceBrands"=PantsIncidenceBrandsv5,"Payforcurrentbrand"=Payforcurrentbrandv5,"PampersKOLrecall"=PampersKOLrecallv5,"UseOfEachPlatform" = useofeachplatformv5)
 
 
 writexl::write_xlsx(list_oe, "ALLOpenEnds File For Coding.xlsx")
 
 
 ### After coding split in to TOM and SpontaneousBrandAwareness and add this to the above output and rename it with _Coded name. Also add the any other coded variable and rename original variable with _Coded name.
 
 
 # Reading coded file -----------------------------------------------------------
 
 dtwoe <- readxl::read_xlsx("../Internal/GP_PG_SA_Baby Care_Feb'2026-Data-2026-03-07_Coded.xlsx", skip = 0)
 

 ### should not have any duplicated variables
 
 
 # ADDING CODED OPEN ENDS -------------------------------------------------------
 
 # OPEN ENDS [UnaidedBrandAwareness-TOM] ----------------------------------------
 
 ### UnaidedBrandAwareness-TOM ### SpontaneousBrandAwareness
 
 ### SPLITTING OPEN ENDS
 
 Unique_Paste <- str_split(dtwoe$SpontaneousBrandAwareness[!is.na(dtwoe$SpontaneousBrandAwareness)],",") %>% unlist() %>% unique()
 
 paste0("Spontaneousbrandawareness_",Unique_Paste[1])
 
 if_else(str_detect(dtwoe$SpontaneousBrandAwareness,Unique_Paste[1]),"Yes","No")
 
 for(j in seq_along(Unique_Paste)){
   new_var <- paste0("SpontaneousBrandAwareness_",Unique_Paste[j])
   dtwoe[[new_var]] <- if_else(str_detect(dtwoe$SpontaneousBrandAwareness,Unique_Paste[j]),"Yes","No")
   
 }
 
 plyr::count(dtwoe$SpontaneousBrandAwareness_Huggies)
 
 dtwoe$`SpontaneousBrandAwareness_N/A` <- NULL 
 
 colnames(select(dtwoe,contains("SpontaneousBrandAwareness_")))
 
 
 # # OPEN ENDS [UnaidedBrandADAwareness-TOM] --------------------------------------
 # 
 # ###UnaidedBrandADAwareness-TOM ###SpontaneousBrandADAwareness
 # 
 # ### SPLITTING OPEN ENDS
 # 
 # Unique_Paste <- str_split(dtwoe$SpontaneousBrandADAwareness[!is.na(dtwoe$SpontaneousBrandADAwareness)],",") %>% unlist() %>% unique()
 # 
 # paste0("SpontaneousBrandADAwareness_",Unique_Paste[1])
 # 
 # if_else(str_detect(dtwoe$SpontaneousBrandADAwareness,Unique_Paste[1]),"Yes","No")
 # 
 # for(j in seq_along(Unique_Paste)){
 #   new_var <- paste0("SpontaneousBrandADAwareness_",Unique_Paste[j])
 #   dtwoe[[new_var]] <- if_else(str_detect(dtwoe$SpontaneousBrandADAwareness,Unique_Paste[j]),"Yes","No")
 #   
 # }
 # 
 # plyr::count(dtwoe$SpontaneousBrandADAwareness_Huggies)
 # 
 # dtwoe$`SpontaneousBrandADAwareness_N/A` <- NULL 
 # 
 # colnames(select(dtwoe,contains("SpontaneousBrandADAwareness")))
 
 
 # OPEN ENDS [UnaidedBrandAwareness-TOM-LineUps] --------------------------------
 
 ### UnaidedBrandAwarenessTOMLineUps ###SpontaneousLineUpsBrandAwareness
 
 ### SPLITTING OPEN ENDS
 
 Unique_Paste <- str_split(dtwoe$SpontaneousLineUpsBrandAwareness[!is.na(dtwoe$SpontaneousLineUpsBrandAwareness)],",") %>% unlist() %>% unique()
 
 paste0("SpontaneousLineUpsBrandAwareness_",Unique_Paste[1])
 
 if_else(str_detect(dtwoe$SpontaneousLineUpsBrandAwareness,Unique_Paste[1]),"Yes","No")
 
 for(j in seq_along(Unique_Paste)){
   new_var <- paste0("SpontaneousLineUpsBrandAwareness_",Unique_Paste[j])
   dtwoe[[new_var]] <- if_else(str_detect(dtwoe$SpontaneousLineUpsBrandAwareness,Unique_Paste[j]),"Yes","No")
   
 }
 
 plyr::count(dtwoe$`SpontaneousLineUpsBrandAwareness_Huggies Dry Comfort`)
 
 dtwoe$`SpontaneousLineUpsBrandAwareness_N/A` <- NULL 
 
 colnames(select(dtwoe,contains("SpontaneousLineUpsBrandAwareness_")))
 
 
 dtwoe <- dplyr::rename(dtwoe,"Province"="Location")
 
 dtwoe <- dplyr::rename(dtwoe,"Age"="Age.1")
 
 # Ordering final data ----------------------------------------------------------
 
 ### Previous column ordering
 
 dt_prev <- readxl::read_xlsx("../Internal/GP_PG_SA_BabyCare_Dec'2025_Data_Final.xlsx",col_types = "text")
 
 ### Using previous names ordering to align the current names ordering
 previous_names <- colnames(dt_prev)
 previous_names <- data.frame(previous_names)
 previous_names <- previous_names %>% dplyr::mutate(id = row_number())
 
 write.csv(previous_names,"previous_colnames_ordering.csv")
 
 # Ordering final data ----------------------------------------------------------
 
 dtwoe$MobileNumber <- NULL
 dtwoe$MobileNumberYN <- NULL
 
 # dtwoe <- select(dtwoe,-c("xxx"))
 
 write.csv(colnames(dtwoe),"Column_names_arranging.csv")
 
 final_sort <- readxl::read_xlsx("Column_names_arranging.xlsx")
 
 dt_final <- dtwoe[,c(unlist(final_sort[1]))]
 
 # dt_final  <- dtwoe[,final_sort[,1]]
 
 # Export final data ------------------------------------------------------------
 
 writexl::write_xlsx(dt_final,"GP_PG_SA_Baby Care_February'2026_Data_Final.xlsx")
 