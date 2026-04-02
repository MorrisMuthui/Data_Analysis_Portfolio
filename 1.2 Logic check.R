## Data check -------
#source("../Scripts/1.3Logic_functions.R")
dt_char1 <- dt1 %>%
  mutate_if(is.factor, as.character)
# dtz_x <- dtz_x %>%
#   mutate(Base = "Total") %>%
#   mutate(Base = factor(Base, levels = "Total"))
#temp_data <- dt_char1
# dt_char1 %>%
#   count(ADM0_NAME)
dt_char1 <- dt_char1 %>%
  mutate(base = 1)
#OperatorID  = NA_character_,
func_drop_case <- function(){
  drop_cases1 <<- tibble::tibble(SurveyId = NA_character_,
                                 UserId = NA_character_,
                                 Country = NA_character_,
                                 "OptIn Date" = NA_character_,
                                 Variable = NA_character_,
                                 Reason = NA_character_)
}
func_drop_case()
# data_name = dt_char1
# var_curr = "Preference"
# var_curr_option = c("XtraCash","Kasaka","Both / Whatever")
# var_check = "XtraCAsh and Kasaka"
# var_check_option = "Yes"
func_check <- function(data_name, var_curr
                       , var_curr_option
                       , var_check = NULL
                       , var_check_option = NULL){
  var_curr_value <- case_when(data_name[[var_curr]] %in% var_curr_option ~ 1)
  var_check_value <- case_when(data_name[[var_check]] %in% var_check_option ~ 1)
  if(!identical(var_curr_value, var_check_value)){
    selection_cases <- (var_curr_value != var_check_value |
                          is.na(var_curr_value) != is.na(var_check_value) |
                          (var_curr_value %in% c(NA,"")) !=  (var_check_value %in% c(NA,"")))
    selection_cases <- if_else(is.na(selection_cases),FALSE, selection_cases)
    #,"OperatorID"
    drop_case <- c("SurveyId","UserId","Country","OptIn Date",
                   "Variable", "Reason") %>%
      purrr::map_dfc(setNames, object = list(character()))
    drop_case <- data_name %>%
      filter(selection_cases) %>%
      select(SurveyId)
    drop_case[["UserId"]] <-  unname(unlist(data_name[selection_cases, "UserId"])) #as.character(data_name[selection_cases, "UserId"])
    drop_case[["Country"]] <-  unname(unlist(data_name[selection_cases, "Country"]))
    drop_case[["OptIn Date"]] <-  unname(unlist(data_name[selection_cases, "OptIn Date"]))
    drop_case[["Variable"]] <-  unname(unlist(data_name[selection_cases, var_curr]))
    drop_case[["Reason"]] <- var_curr
    drop_cases1 <- drop_cases1 %>%
      bind_rows(drop_case)
  }
  print(drop_cases1)
  return(drop_cases1)
}
code_workingx <- code_working4 %>%
  mutate(Codex = str_replace_all(Codes,"[0-9]+\\)",'","')) %>%
  select(QName, QType, Codes, Codex) %>%
  mutate(Codex = str_remove(Codex, '^\\",')) %>%
  mutate(Codex = str_c(Codex,'"')) %>%
  mutate(Codex = str_remove_all(Codex, "\\r\\n")) %>%
  mutate(Codex = str_remove_all(Codex, '"')) %>%
  mutate(Codex = str_replace_all(Codex, "’","'")) #%>%
# splitstackshape::cSplit(splitCols = "Codex", sep = ",", direction = "long")
# var1 = "NoLoan"
# var2 = "TakeLoan"
# option_choice_2 = "No"
# full_base = FALSE
func_check_trunc <- function(var1, var2 = NULL, option_choice_2 = NULL, full_base = TRUE){
  # option_choice_1 <- noquote(unlist(strsplit(noquote(code_workingx$Codex[code_workingx$QName == var1]),split = ",")))
  option_choice_1 <- unlist(strsplit(code_workingx$Codex[code_workingx$QName == var1], split = ","))
  if(full_base){
    drop_cases1 <- func_check(data_name = dt_char1
                              , var_curr = var1
                              , var_curr_option = option_choice_1
                              , var_check = "base"
                              , var_check_option = 1)
  }
  if(!full_base){
    #option_choice_2 <-  unlist(strsplit(code_workingx$Codex[code_workingx$QName == var2], split = ","))
    drop_cases1 <- func_check(data_name = dt_char1
                              , var_curr = var1
                              , var_curr_option = option_choice_1
                              , var_check = var2
                              , var_check_option = option_choice_2)
  }
  return(drop_cases1)
}
func_drop_case()
# data_setname = dt_char1
# var_name = "HHMembers"
func_check_sata <- function(data_setname = dt_char1,var_name, exclude_var =  NULL,
                            full_base = TRUE, var2 = NULL, option_choice_2 = NULL){
  var_name_quo <- quo(var_name)
  data_setname <- data_setname %>%
    unite(var_name_x, contains(var_name),
          sep = "|",remove = F)
  data_setname <- data_setname %>%
    mutate(var_name_x = if_else(str_detect(var_name_x, "Yes"),
                                "YES",""))
  colnames(data_setname)[colnames(data_setname) == "var_name_x"] <- var_name
  if(full_base){
    drop_cases1 <<- func_check(data_name = data_setname
                               , var_curr = var_name
                               , var_curr_option = c("YES")
                               , var_check = "base"
                               , var_check_option = 1)
  }
  if(!full_base){
    drop_cases1 <<- func_check(data_name = data_setname
                               , var_curr = var_name
                               , var_curr_option = c("YES")
                               , var_check = var2
                               , var_check_option = option_choice_2)
  }
  data_setname <- data_setname %>%
    select(-!!var_name_quo)
  return(data_setname)
}
#



# func_check_from_sata <- function(data_setname = dt_char1,var_name, exclude_var =  NULL,
#                             full_base = TRUE, var2_sata = NULL, option_choice_2 = NULL){
#
#   var_name_quo <- quo(var_name)
#
#   data_setname <- data_setname %>%
#     unite(var_name_x, contains(var_name),
#           sep = "|",remove = F)
#
#
#   data_setname <- data_setname %>%
#     mutate(var_name_x = if_else(str_detect(var_name_x, "Yes"),
#                                 "YES",""))
#
#   colnames(data_setname)[colnames(data_setname) == "var_name_x"] <- var_name
#
#
#   #Option from SATA
#
#   var2_sata_quo <- quo(var2_sata)
#
#   data_setname <- data_setname %>%
#     unite(var2_sata_x, contains(var2_sata),
#           sep = "|",remove = F)
#
#
#   data_setname <- data_setname %>%
#     mutate(var2_sata_x = if_else(str_detect(var2_sata_x, "Yes"),
#                                 "YES",""))
#
#   colnames(data_setname)[colnames(data_setname) == "var2_sata_x"] <- var2_sata
#
#
#
#   if(full_base){
#
#     drop_cases1 <<- func_check(data_name = data_setname
#                                , var_curr = var_name
#                                , var_curr_option = c("YES")
#                                , var_check = "base"
#                                , var_check_option = 1)
#
#   }
#
#
#   if(!full_base){
#
#     drop_cases1 <<- func_check(data_name = data_setname
#                                , var_curr = var_name
#                                , var_curr_option = c("YES")
#                                , var_check = var2_sata
#                                , var_check_option = option_choice_2)
#
#   }
#
#
#
#
#   data_setname <- data_setname %>%
#     select(-!!var_name_quo) %>%
#     select(-!!var2_sata_quo)
#
#   return(data_setname)
#
#
# }
# drop_cases1 <- func_check(data_name = dt_char1
#                           , var_curr = "Introduction"
#                           , var_curr_option = "CONTINUE"
#                           , var_check = "base"
#                           , var_check_option = 1)
#dt_char1[1,"RESPSex"] <- NA

# dt_char1$BirthYear <- as.numeric(dt_char1$BirthYear)%>% round(digits=0)


drop_cases1 <- func_check(data_name = dt_char1
                          , var_curr = "BirthYear"
                          , var_curr_option = as.character(18:40)
                          , var_check = "base"
                          , var_check_option = 1)

drop_cases1 <- func_check_trunc(var1 = 'Gender')

drop_cases1 <- func_check_trunc(var1 = 'Location')

drop_cases1 <- func_check_trunc(var1 = 'HouseholdIncome')

drop_cases1 <- func_check_trunc(var1 = 'Race')

drop_cases1 <- func_check_trunc(var1 = "Parent/GuardianofBabies0-3WhoHaven'tFinishedToiletTraining")

dt_char1$YoungestChildAge <- as.numeric(dt_char1$YoungestChildAge) %>% round(digits=0)

drop_cases1 <- func_check(data_name = dt_char1
                          , var_curr = "YoungestChildAge"
                          , var_curr_option = as.character(1:36)
                          , var_check = "base"
                          , var_check_option = 1)


# Main section -----------------------------------------------------------------

dt_char1$logicTOM <- if_else(!dt_char1$`UnaidedBrandAwareness-TOM+ALL` %in% c("N/A",NA,"NA",""), "Yes","No")

table(dt_char1$logicTOM)

drop_cases1 <- func_check(data_name = dt_char1
                          , var_curr = "logicTOM"
                          , var_curr_option = c("Yes")
                          , var_check = "base"
                          , var_check_option = 1)


dt_char1$logicTOMLineups <- if_else(!dt_char1$`UnaidedBrandAwareness-TOM+LineUps` %in% c("N/A",NA,"NA",""), "Yes","No")

table(dt_char1$logicTOMLineups)

drop_cases1 <- func_check(data_name = dt_char1
                          , var_curr = "logicTOMLineups"
                          , var_curr_option = c("Yes")
                          , var_check = "base"
                          , var_check_option = 1)


dt_char1$logicValuePerceptionFeatures <- if_else(!dt_char1$`ValuePerceptionFeatures` %in% c("N/A",NA,"NA",""), "Yes","No")

table(dt_char1$logicValuePerceptionFeatures)

drop_cases1 <- func_check(data_name = dt_char1
                          , var_curr = "logicValuePerceptionFeatures"
                          , var_curr_option = c("Yes")
                          , var_check = "base"
                          , var_check_option = 1)

dt_char1$logicValuePerceptionNEW <- if_else(!dt_char1$`ValuePerceptionNEW` %in% c("N/A",NA,"NA",""), "Yes","No")

table(dt_char1$logicValuePerceptionNEW)

drop_cases1 <- func_check(data_name = dt_char1
                          , var_curr = "logicValuePerceptionNEW"
                          , var_curr_option = c("Yes")
                          , var_check = "base"
                          , var_check_option = 1)

dt_char1 <- func_check_sata(var_name = 'AidedBrandAwareness')

dt_char1 <- func_check_sata(var_name = 'AwarenessPampersSubBrands',
                            var2 = 'AidedBrandAwareness_Pampers',
                            option_choice_2 = c('Yes'),
                            full_base = FALSE)

dt_char1$logicAwarenessPampersSubBrands <- if_else(dt_char1$`AwarenessPampersSubBrands_Pampers premium care nappies` == "Yes"|dt_char1$`AwarenessPampersSubBrands_Pampers premium care Pants` == "Yes", "Yes","No")

table(dt_char1$logicAwarenessPampersSubBrands)

dt_char1$logicPampersPremiumRecall <- if_else(!dt_char1$`PampersPremiumRecall` %in% c("N/A",NA,"NA",""), "Yes","No")

table(dt_char1$logicPampersPremiumRecall)

drop_cases1 <- func_check(data_name = dt_char1
                          , var_curr = "logicPampersPremiumRecall"
                          , var_curr_option = c("Yes")
                          , var_check = "logicAwarenessPampersSubBrands"
                          , var_check_option = "Yes")

dt_char1 <- func_check_sata(var_name = 'PenetrationP3M')

drop_cases1 <- func_check_trunc(var1 = "PenetrationMostP3M")


dt_char1 <- func_check_sata(var_name = 'PenetrationPampersSubBrandsP3M',
                            var2 = 'PenetrationP3M_Pampers',
                            option_choice_2 = c('Yes'),
                            full_base = FALSE)

dt_char1 <- func_check_sata(var_name = 'PenetrationP4W')

dt_char1 <- func_check_sata(var_name = 'PenetrationPampersSubBrandsP4W',
                            var2 = 'PenetrationP4W_Pampers',
                            option_choice_2 = c('Yes'),
                            full_base = FALSE)

drop_cases1 <- func_check_trunc(var1 = "PenetrationPampersMostP4W",
                                var2 = "PenetrationP4W_Pampers",
                                option_choice_2 = c("Yes"),
                                full_base = FALSE)

dt_char1$logicPenetrationPampersSubBrandsP4W <- if_else(dt_char1$`PenetrationPampersSubBrandsP4W_Pampers aloe pullups/ ultra skin comfort pants` == "Yes"|dt_char1$`PenetrationPampersSubBrandsP4W_Pampers premium care Pants` == "Yes", "Yes","No")

table(dt_char1$logicPenetrationPampersSubBrandsP4W)

drop_cases1 <- func_check_trunc(var1 = "PantsUsage",
                                var2 = "logicPenetrationPampersSubBrandsP4W",
                                option_choice_2 = c("Yes"),
                                full_base = FALSE)

dt_char1 <- func_check_sata(var_name = 'PantsDriver',
                            var2 = 'logicPenetrationPampersSubBrandsP4W',
                            option_choice_2 = c('Yes'),
                            full_base = FALSE)

dt_char1$logicEverUsedPants <- if_else(dt_char1$PantsUsage %in% c("I sometimes use pull ups and sometimes taped nappies","I exclusively use pull ups the entire time"), "No","Yes")

table(dt_char1$logicEverUsedPants)

drop_cases1 <- func_check_trunc(var1 = "EverUsedPants",
                                var2 = "logicEverUsedPants",
                                option_choice_2 = c("Yes"),
                                full_base = FALSE)

dt_char1$logicPantsIncidenceBrands <- if_else(!dt_char1$`PantsIncidenceBrands` %in% c("N/A",NA,"NA",""), "Yes","No")

table(dt_char1$logicPantsIncidenceBrands)

drop_cases1 <- func_check(data_name = dt_char1
                          , var_curr = "logicPantsIncidenceBrands"
                          , var_curr_option = c("Yes")
                          , var_check = "EverUsedPants"
                          , var_check_option = "Yes")

drop_cases1 <- func_check_trunc(var1 = "PantsAdoption",
                                var2 = "EverUsedPants",
                                option_choice_2 = c("Yes"),
                                full_base = FALSE)

dt_char1 <- func_check_sata(var_name = 'PantsLoyalty',
                            var2 = 'PantsAdoption',
                            option_choice_2 = c("Only one more time and then stopped",
                                                "Only two more times and then stopped",
                                                "Only three more times and then stopped",
                                                "More than three more times and then stopped",
                                                "I always continued to buy pants after 1st trial to date"),
                            full_base = FALSE)


dt_char1 <- func_check_sata(var_name = 'PantsBarriers',
                            var2 = 'PantsAdoption',
                            option_choice_2 = c("Only one more time and then stopped",
                                                "Only two more times and then stopped",
                                                "Only three more times and then stopped",
                                                "More than three more times and then stopped",
                                                "Never purchased again after 1st trial"),
                            full_base = FALSE)

dt_char1 <- func_check_sata(var_name = 'Consideration')

dt_char1$logicConsiderationPampers <- if_else(dt_char1$`Consideration_Pampers` == "Yes"|dt_char1$PenetrationP3M_Pampers == "Yes","Yes","No")

dt_char1 <- func_check_sata(var_name = 'ConsiderationPampers',
                            var2 = 'logicConsiderationPampers',
                            option_choice_2 = c('Yes'),
                            full_base = FALSE)

dt_char1$logicPayforcurrentbrand <- if_else(!dt_char1$`Payforcurrentbrand` %in% c("N/A",NA,"NA",""), "Yes","No")

table(dt_char1$logicPayforcurrentbrand)

drop_cases1 <- func_check(data_name = dt_char1
                          , var_curr = "logicPayforcurrentbrand"
                          , var_curr_option = c("Yes")
                          , var_check = "base"
                          , var_check_option = 1)

drop_cases1 <- func_check_trunc(var1 = 'PriceperceptionPC')

### logic - Rating

dt_char1$logicAidedPampers <- if_else((dt_char1$AidedBrandAwareness_Pampers == "Yes" & dt_char1$PenetrationP4W_Pampers  == "Yes" )|(dt_char1$AidedBrandAwareness_Pampers == "Yes" & dt_char1$Consideration_Pampers == "Yes"),"Yes","")

dt_char1$logicAidedHuggies <- if_else((dt_char1$AidedBrandAwareness_Huggies == "Yes" & dt_char1$PenetrationP4W_Huggies  == "Yes" )|(dt_char1$AidedBrandAwareness_Huggies == "Yes" & dt_char1$Consideration_Huggies == "Yes"),"Yes","")

dt_char1$logicAidedCuddlers <- if_else((dt_char1$AidedBrandAwareness_Cuddlers == "Yes" & dt_char1$PenetrationP4W_Cuddlers  == "Yes" )|(dt_char1$AidedBrandAwareness_Cuddlers == "Yes" & dt_char1$Consideration_Cuddlers == "Yes"),"Yes","")

dt_char1$logicAidedLovies <- if_else((dt_char1$AidedBrandAwareness_Lovies == "Yes" & dt_char1$PenetrationP4W_Lovies  == "Yes" )|(dt_char1$AidedBrandAwareness_Lovies == "Yes" & dt_char1$Consideration_Lovies == "Yes"),"Yes","")

dt_char1$logicAidedClicksmadeforbaby <- if_else((dt_char1$`AidedBrandAwareness_Clicks made 4 baby` == "Yes" & dt_char1$`PenetrationP4W_Clicks made 4 baby` == "Yes" )|(dt_char1$`AidedBrandAwareness_Clicks made 4 baby` == "Yes" & dt_char1$`Consideration_Clicks made 4 baby`== "Yes"),"Yes","")

dt_char1$logicAideddischembaby <- if_else((dt_char1$`AidedBrandAwareness_Dischem Baby Things` == "Yes" & dt_char1$`PenetrationP4W_Dischem Baby Things` == "Yes" )|(dt_char1$`AidedBrandAwareness_Dischem Baby Things` == "Yes" & dt_char1$`Consideration_Dischem Baby Things`== "Yes"),"Yes","")

dt_char1$logicAidedRetailerBrand <- if_else((dt_char1$`AidedBrandAwareness_Retailer Brand` == "Yes" & dt_char1$`PenetrationP4W_Retailer Brand` == "Yes" )|(dt_char1$`AidedBrandAwareness_Retailer Brand` == "Yes" & dt_char1$`Consideration_Retailer Brand`== "Yes"),"Yes","")

list_Aided <- dt_char1 %>%
  select(contains("logicAided")) %>%
  colnames(); list_Aided

list_Rating <- dt_char1 %>%
  select(contains("Rating"),-contains("None"),-contains("Rating: Other Retailer Brands e.g. Tiny Tots")) %>%
  colnames(); list_Rating


for( i in seq_along(list_Aided)){
  print(str_c(list_Aided[i], " - ", list_Rating[i]))

  drop_cases1 <- func_check(data_name = dt_char1
                            , var_curr = list_Rating[i]
                            , var_curr_option = c("1=Terrible","2=2","3=3","4=4","5=5",
                                                  "6=6","7=7","8=8","9=9","10=Perfect")
                            , var_check =  list_Aided[i]
                            , var_check_option = "Yes")


}

### logic - VFM

list_VFM <- dt_char1 %>%
  select(contains("VFM")) %>%
  colnames()


for( i in seq_along(list_Aided)){
  print(str_c(list_Aided[i], " - ", list_VFM[i]))

  drop_cases1 <- func_check(data_name = dt_char1
                            , var_curr = list_VFM[i]
                            , var_curr_option = c("1=Poor value for money","2=2","3=3","4=4",
                                                  "5=Good value for money")
                            , var_check =  list_Aided[i]
                            , var_check_option = "Yes")


}


### Rating/VFM replacements

# dt_char1 <- dt_char1 %>%
#   mutate(across(everything(), ~str_replace_all(., "=Good value for money","")))
#
# dt_char1 <- dt_char1 %>%
#   mutate(across(everything(), ~str_replace_all(., "= Perfect","")))


# dt_char1 <- dt_char1 %>%
#   mutate(across(contains("Rating"), ~str_replace_all(., "N/A", "0")))
#
# dt_char1 <- dt_char1 %>%
#   mutate(across(contains("Rating"), ~replace(., is.na(.), 0)))
#
# dt_char1 <- dt_char1 %>% mutate(across(contains("Rating"), ~as.numeric(.)))
#
# dt_char1 <- dt_char1 %>% rowwise() %>% mutate(logicRatingsum = sum(across(starts_with("Rating")), na.rm = T))

### Rating VFM sum check

### Sum across the brands should be Max of 60 and minimum of 1
### There are 6 numbers (Assuming each get a maximum score of 10 we get 60)

# drop_cases1 <- func_check(data_name = dt_char1
#                           , var_curr = "logicRatingsum"
#                           , var_curr_option = c(as.character(1:60))
#                           , var_check =  "base"
#                           , var_check_option = 1)


### logic - VFMforPC & VFMforPants

list_VFMPCPants <- dt_char1 %>%
  select(contains(c("VFMforPC","VFMforPants"))) %>%
  colnames()


for( i in seq_along(list_VFMPCPants)){
  print(list_VFMPCPants[i])
  
  drop_cases1 <- func_check(data_name = dt_char1
                            , var_curr = list_VFMPCPants[i]
                            , var_curr_option = c("1=Poor value for money","2=2","3=3","4=4",
                                                  "5=Good value for money","6=Not aware of this brand")
                            , var_check =  "base"
                            , var_check_option = 1)
  
}

# # #### Logic check [EquityAttributes]
# 
# # Define the option names
# option_names <- c("Is a brand I can trust",
#                   "Provides the best protection for my baby's skin",
#                   "Helps keep my baby dry even overnight",
#                   "Provides the best leakage protection",
#                   "Cares for my baby's happy/ healthy development",
#                   "Provides the most comfortable fit for my baby",
#                   "Has the most delightful and cute designs",
#                   "Is environmentally friendly",
#                   "Is recommended by experts",
#                   "Is recommended by moms")
# 
# # Loop through each option and create a combined variable as logicEquityAttributes_<option>
# for (option in option_names) {
#   # Clean the option name by removing unwanted characters
#   clean_option <- gsub("[']", "", option)  # Remove single quotes
#   clean_option <- gsub(" ", "", clean_option)  # Remove spaces
#   clean_option <- gsub("\\[", "", clean_option)  # Remove opening square bracket
#   clean_option <- gsub("\\]", "", clean_option)  # Remove closing square bracket
#   clean_option <- gsub("\\/", "", clean_option)  # Remove slash
# 
#   # Get the columns that correspond to the current option
#   option_columns <- grep(paste0("EquityAttributes: ", option), colnames(dt_char1), value = TRUE)
# 
#   # Create a new variable (logicEquityAttributes_<cleaned_option>) indicating if any of the responses for the option is 'Yes'
#   dt_char1[[paste0("logicEquityAttributes_", clean_option)]] <- apply(dt_char1[, option_columns], 1, function(x) {
#     # Check if there is any non-empty response
#     if (any(x == "Yes")) {
#       return("Yes")
#     } else {
#       return("No")
#     }
#   })
# }
# 
# # Print the updated data frame with the new logicEquityAttributes variables
# sata_logic <- select(dt_char1,contains("logicEquityAttributes")) %>% colnames()
# # xx <- select(dt_char1,contains("logicEquityAttributes"))
# 
# for(i in seq_along(sata_logic)){
# 
#   print(str_c(sata_logic[i]))
# 
#   drop_cases1 <- func_check(data_name = dt_char1
#                             , var_curr = sata_logic[i]
#                             , var_curr_option = c("Yes")
#                             , var_check = "base"
#                             , var_check_option = 1)
# }

drop_cases1 <- func_check_trunc(var1 = "DailyCount")

dt_char1 <- func_check_sata(var_name = "ContentPlatforms")

# #### Logic check ["UseOfEachPlatform]

names(dt_char1) <- str_replace_all(names(dt_char1), "UseOfEachPlatform \\(([^)]+)\\)", "UseOfEachPlatform: \\1")

colnames(dt_char1) <- colnames(dt_char1)  %>% str_replace_all("Smart TV \\[Netflix \\/ OTT \\/ Prime \\/ etc\\]","Smart TV")

# Define the option names
option_names <- c("Tiktok",
                  "Instagram",
                  "Facebook",
                  "YouTube",
                  "DSTV",
                  "Smart TV",
                  "Other [specify]")

# Loop through each option and create a combined variable as logicEquityAttributes_<option>
for (option in option_names) {
  # Clean the option name by removing unwanted characters
  clean_option <- gsub("[']", "", option)  # Remove single quotes
  clean_option <- gsub(" ", "", clean_option)  # Remove spaces
  clean_option <- gsub("\\[", "", clean_option)  # Remove opening square bracket
  clean_option <- gsub("\\]", "", clean_option)  # Remove closing square bracket
  clean_option <- gsub("\\/", "", clean_option)  # Remove slash

  # Get the columns that correspond to the current option
  option_columns <- grep(paste0("UseOfEachPlatform: ", option), colnames(dt_char1), value = TRUE)

  # Create a new variable (logicEquityAttributes_<cleaned_option>) indicating if any of the responses for the option is 'Yes'
  dt_char1[[paste0("logicUseOfEachPlatform_", clean_option)]] <- apply(dt_char1[, option_columns], 1, function(x) {
    # Check if there is any non-empty response
    if (any(x == "Yes")) {
      return("Yes")
    } else {
      return("No")
    }
  })
}

# table(dt_char1$logicUseOfEachPlatform_SmartTV)

### Print the updated data frame with the new logicEquityAttributes variables
sata_logic <- select(dt_char1,contains("logicUseOfEachPlatform")) %>% colnames()
sata_logic <- select(dt_char1,contains("logicUseOfEachPlatform"),-contains("Other [specify]_other")) %>% colnames()
sata_logic <- select(dt_char1,contains("logicUseOfEachPlatform"),-contains("Otherspecify")) %>% colnames()
### base - check
basecheck_logic <- select(dt_char1,
                          contains("ContentPlatforms"),
                          -contains("Other [specify]_other"),
                          -contains("Other [specify]")) %>%
  colnames()

for(i in seq_along(sata_logic)){

  print(str_c(sata_logic[i]))

  drop_cases1 <- func_check(data_name = dt_char1
                            , var_curr = sata_logic[i]
                            , var_curr_option = c("Yes")
                            , var_check = basecheck_logic[i]
                            , var_check_option = "Yes")
}

drop_cases1 <- func_check_trunc(var1 = "NumChildren")

drop_cases1 <- func_check_trunc(var1 = "ChildrenUnder3")

dt_char1 <- func_check_sata(var_name = "Store")

drop_cases1 <- func_check_trunc(var1 = "SizeDiaper")

drop_cases1 <- func_check_trunc(var1 = "AttentionCheck")

drop_cases1 <- func_check_trunc(var1 = "PampersKOLad")

dt_char1$logicPampersKOLrecall <- if_else(!dt_char1$`PampersKOLrecall` %in% c("N/A",NA,"NA",""), "Yes","No")

table(dt_char1$logicPampersKOLrecall)

drop_cases1 <- func_check(data_name = dt_char1
                          , var_curr = "logicPampersKOLrecall"
                          , var_curr_option = c("Yes")
                          , var_check = "PampersKOLad"
                          , var_check_option = "Yes")


dt_char1$logicBrandinAdvert_BreatheInBreatheOut <- if_else(!dt_char1$BrandinAdvert_BreatheInBreatheOut %in% c("N/A",NA,"NA",""), "Yes","No")
dt_char1$logicBrandinAdvert_ProductTour <- if_else(!dt_char1$BrandinAdvert_ProductTour %in% c("N/A",NA,"NA",""), "Yes","No")
dt_char1$logicBrandinAdvert_TapedFailure <- if_else(!dt_char1$BrandinAdvert_TapedFailure %in% c("N/A",NA,"NA",""), "Yes","No")
dt_char1$logicBrandinAdvert_HuggiesGoldSoftSkin <- if_else(!dt_char1$BrandinAdvert_HuggiesGoldSoftSkin %in% c("N/A",NA,"NA",""), "Yes","No")


list_seen <- c("SeenAd_BreatheInBreatheOut","SeenAd_ProductTour",
               "SeenAd_TapedFailure","SeenAd_HuggiesGoldSoftSkin")

list_advert <- c("logicBrandinAdvert_BreatheInBreatheOut","logicBrandinAdvert_ProductTour",
                 "logicBrandinAdvert_TapedFailure","logicBrandinAdvert_HuggiesGoldSoftSkin")

list_intent <- c("PurchaseIntent_BreatheInBreatheOut","PurchaseIntent_ProductTour",
                 "PurchaseIntent_TapedFailure","PurchaseIntent_HuggiesGoldSoftSkin")

list_recall <- c("MessageRecall_BreatheInBreatheOut_","MessageRecall_ProductTour_",
                 "MessageRecall_TapedFailure_","MessageRecall_HuggiesGoldSoftSkin_")


for(i in seq_along(list_seen)){

  drop_cases1 <- func_check_trunc(var1 = list_seen[i])

  drop_cases1 <- func_check(data_name = dt_char1
                            , var_curr = list_advert[i]
                            , var_curr_option = c("Yes")
                            , var_check = list_seen[i]
                            , var_check_option = "Yes")

  drop_cases1 <- func_check_trunc(var1 = list_intent[i],
                                  var2 = list_seen[i],
                                  option_choice_2 = "Yes",
                                  full_base = FALSE)

  dt_char1 <- func_check_sata(var_name = list_recall[i],
                              var2 = list_seen[i],
                              option_choice_2 = c('Yes'),
                              full_base = FALSE)


}


drop_cases1 <- drop_cases1 %>% mutate(across(everything(), ~str_replace_all(., "logic","")))

openxlsx::write.xlsx(drop_cases1,paste0("../Internal/Dropcase_",excel_file_name),overwrite = TRUE)
