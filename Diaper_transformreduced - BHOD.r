
# Clear the environment --------------------------------------------------------

rm(list = ls())

start_time = Sys.time()


# Encoding UTF-8 ---------------------------------------------------------------

source.utf8 <- function(f) {
  l <- readLines(f, encoding="UTF-8")
  eval(parse(text=l),envir=.GlobalEnv)
}

# Diaper Category --------------------------------------------------------------

# 0. Setting working directory -------------------------------------------------

#setwd("~/../../OneDrive/Desktop/PG/Babycare/February'25/Client Reduced Data/Working")


setwd ("~/../Desktop/P&G/25-26 FY/South Africa/P&G SA Babycare BHT FY 25-26/Data/Wave 4/Client Reduced Data/Working")

file_path <- "Desktop/P&G/25-26 FY/South Africa/P&G SA Babycare BHT FY 25-26/Data/Wave 4/Client Reduced Data/Working"


sub_form_file_name <-  "../Script/GP_PG_SA_Baby Care_QR feb updated V2.xlsx"

output_file_name_sav_excel <- "GeoPoll_PG_Baby Care_Wave 4 Feb'26"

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


#Libraries

pkg <- "pacman"

if(!(pkg %in% installed.packages()[,1])){install.packages(pkg)}

pacman::p_load("openxlsx","readxl","data.table","stringr","tidyr","dplyr","lubridate","hms","gmodels","sqldf","purrr")


# Getting GBS data -------------------------------------------------------------

#### Reading data file
dt <- readxl::read_xlsx("../Working/Geopoll_P&G_SA_Babycare_Aug2021_Feb2026_Final_dash_Feb_only.xlsx",col_types = "text")


# dt2 <- dt[dt$month_year == "Dec'25",]
# 
# dt2x <- dt2
# dt2 <- dt2x

colnames(select(dt,contains("Each")))

# dt2 <- dt2 %>% dplyr::mutate(id = row_number())

dt2 <- dt
# Drop variables that will not be used ------------------------------------

dt2$Copy_AD_1 <- NULL 
dt2$Copy_AD_2 <- NULL 
dt2$Copy_AD_3 <- NULL 
dt2$Copy_AD_4 <- NULL 
dt2$Copy_AD_5 <- NULL 
dt2$Copy_AD_6 <- NULL 
dt2$Copy_AD_7 <- NULL
dt2$Copy_AD_8 <- NULL

dt2$totalspontaneousbrandadawareness.none <- NULL
dt2$babies03whohaventfinishedtoilettraining <- NULL
dt2$city <- NULL 

#### Dropping variables Never included since September 2019
dt2 <- select(dt2, -c("firsttimepurchases","packsizepurchased","likepamperspants","likehuggiespants","likehuggiespants1","likeloviespants","likeloviespants1","likeclickspullups"),-contains("useofeachplatform.other.specify."))

# Drop variables with blanks all through ---------------------------------------
""
dt2_empty  <- Filter(function(x) (all(x %in% c("",NA,"N/A"))), dt2)

dt2_v2  <- Filter(function(x) (!all(x %in% c("",NA,"N/A"))), dt2)

length(dt2)
length(dt2) - length(dt2_v2)
length(dt2_v2)

dt2 <- dt2_v2

# Correction on column names ---------------------------------------------------

# colnames (dt2) <- colnames (dt2) %>% str_replace_all(c("retailer.brands."="retailer brand ","retailer.brand."="retailer brand ","retailerbrand"="retailer brand","retailer.brand"="retailer brand","the.diaper.leaked.urine"="The diaper leaked [urine]","the.diaper.leaked.poo"="The diaper leaked [poo]","my.baby.had.a.skin.reaction.redness.or"="My baby had a skin reaction [redness or irritation]","the.tapes.did.not.stick.properly"="The tapes did not stick properly / they came loose","the.sides.of.the.pants.diaper.tore"="The sides of the pants diaper tore"))
# 
# ### toptwoproblems
# 
# colnames(select(dt2,contains("top")))
# 
# colnames (dt2) <- colnames (dt2) %>% str_replace_all(c(
# "toptwoproblems.1"="toptwoproblems.Getting baby to sleep after midnight wakeups due to a wet/leaky nappy is challenging",
# "toptwoproblems.2"="toptwoproblems.Rashes and Bum burn causes my baby to be irritable and uncomfortable in movement",
# "toptwoproblems.3"="toptwoproblems.When the baby is in a diaper for a long time their skin becomes pruned/wrinkled and I worry it could cause redness or bum burn",
# "toptwoproblems.4"="toptwoproblems.I worry that the material of the diaper causes rubbing & chafing of my baby’s skin turning it sore",
# "toptwoproblems.5"="toptwoproblems.Baby’s movement cause the diaper to become lose and gap thereby causing leaks",
# "toptwoproblems.6"="toptwoproblems.Smell of the poo/pee trapped in the diaper overpowers baby's beautiful smell",
# "toptwoproblems.7"="toptwoproblems.Diaper change is a struggle as baby keeps wriggling and moving around",
# "toptwoproblems.8"="toptwoproblems.Diaper gives the impression [sag/dirty/bulky] that it has been on for long despite recent change"))


# [Adding] Total Brand Awareness -----------------------------------------------

### Create TOM variables {Aided and Aided AD}

# dt2$`BrandAwareness-TOM`  <- dt2$unaidedbrandawareness.tom
# dt2$`BrandADAwareness-TOM` <- dt2$unaidedbrandadawareness.tom

dt2 <- select(dt2,-contains("totalspontaneousbrandawareness")) ### Drop totalspontaneousbrandawareness

spont_brand <- colnames(select(dt2,contains("spontaneousbrandawareness")));spont_brand
spont_brand_names <- str_replace_all(spont_brand,"spontaneousbrandawareness.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(spont_brand)) {
  dt2[spont_brand[i]] <- str_replace_all(dt2[[spont_brand[i]]],"Yes",spont_brand_names[i])
  dt2[spont_brand[i]] <- str_replace_all(dt2[[spont_brand[i]]],"^No$","")
}

xx <- unite(dt2,Spont,c("unaidedbrandawareness.tom",spont_brand),sep="|")
xx <- select(xx,Spont)
xx <- data.table::data.table(TotalSpontaneousBrandAwareness = str_replace_all(xx[["Spont"]],"\\|{2,}","\\|") %>% str_replace_all("\\|$",""))

dt2 <- bind_cols(dt2,xx)

dt2$TotalSpontaneousBrandAwareness <- str_replace_all(dt2$TotalSpontaneousBrandAwareness,"(\\|NA){1,}","")

dt2 <- splitstackshape::cSplit(dt2, "TotalSpontaneousBrandAwareness", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`TotalSpontaneousBrandAwareness`[dt2$`TotalSpontaneousBrandAwareness` == "NA"] <- ""

### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPTotalSpontaneousBrandAwareness"="TotalSpontaneousBrandAwareness")

dt2 <- select(dt2,-contains("spontaneousbrandawareness.")) ### Drop spontaneousbrandawareness

### Confirming the split columns
colnames(select(dt2,contains("TotalSpontaneousBrandAwareness")))

### base check
dplyr::if_else(dt2$BSPTotalSpontaneousBrandAwareness != "",1,0) %>% plyr::count()


# [Adding] Total LineUps Brand Awareness ---------------------------------------

### Create TOM variables {Aided and Aided AD}

dt2 <- data.frame(dt2)

dt2$`BrandLineUpsAwareness-TOM`  <- dt2$unaidedbrandawarenesstomlineups

spont_brand <- colnames(select(dt2,contains("spontaneouslineupsbrandawareness")));spont_brand
spont_brand_names <- str_replace_all(spont_brand,"spontaneouslineupsbrandawareness.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(spont_brand)) {
  dt2[spont_brand[i]] <- str_replace_all(dt2[[spont_brand[i]]],"Yes",spont_brand_names[1])
  dt2[spont_brand[i]] <- str_replace_all(dt2[[spont_brand[i]]],"^No$","")
}

xx <- unite(dt2,Spont,c("unaidedbrandawarenesstomlineups",spont_brand),sep="|")
xx <- select(xx,Spont)
xx <- data.table::data.table(TotalSpontaneousLineUpsBrandAwareness = str_replace_all(xx[["Spont"]],"\\|{2,}","\\|") %>% str_replace_all("\\|$",""))

dt2 <- bind_cols(dt2,xx)

dt2$TotalSpontaneousLineUpsBrandAwareness <- str_replace_all(dt2$TotalSpontaneousLineUpsBrandAwareness,"(\\|NA){1,}","")

dt2 <- splitstackshape::cSplit(dt2, "TotalSpontaneousLineUpsBrandAwareness", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`TotalSpontaneousLineUpsBrandAwareness`[dt2$`TotalSpontaneousLineUpsBrandAwareness` == "NA"] <- ""

### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPTotalSpontaneousLineUpsBrandAwareness"="TotalSpontaneousLineUpsBrandAwareness")

dt2 <- select(dt2,-contains("spontaneouslineupsbrandawareness.")) ### Drop spontaneouslineupsbrandawareness

### Confirming the split columns
colnames(select(dt2,contains("TotalSpontaneousLineUpsBrandAwareness")))

### base check
dplyr::if_else(dt2$BSPTotalSpontaneousLineUpsBrandAwareness != "",1,0) %>% plyr::count()

dt2$unaidedbrandawarenesstomlineups <- NULL 

# Adding SATA questions [Aided Brand Awareness] --------------------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

aided_c <- colnames(dt2)[str_detect(colnames(dt2),"^aidedbrandawareness")];aided_c
aided_c_names <- str_replace_all(aided_c,"aidedbrandawareness.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(aided_c)) {
  dt2[aided_c[i]] <- str_replace_all(dt2[[aided_c[i]]],"^Yes$",aided_c_names[i])
  dt2[aided_c[i]] <- str_replace_all(dt2[[aided_c[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,aided_c,c(aided_c),sep="|")
xx <- select(xx,aided_c)
xx <- data.table::data.table(AidedBrandAwareness = str_replace_all(xx[["aided_c"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))
dt2 <- bind_cols(dt2,xx)

dt2$AidedBrandAwareness <- dt2$AidedBrandAwareness %>% str_replace_all("\\|NA","")


dt2 <- splitstackshape::cSplit(dt2, "AidedBrandAwareness", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`AidedBrandAwareness`[dt2$`AidedBrandAwareness` == "NA"] <- ""

### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPAidedBrandAwareness"="AidedBrandAwareness")

dt2 <- select(dt2,-contains("aidedbrandawareness.")) ### Drop aidedbrandawareness

### Confirming the split columns
colnames(select(dt2,contains("AidedBrandAwareness")))


### base check
dplyr::if_else(dt2$BSPAidedBrandAwareness != "",1,0) %>% plyr::count()


# Adding SATA questions [PenetrationP3M] ---------------------------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

p3m_c <- colnames(select(dt2,contains("penetrationp3m")));p3m_c
p3m_c_names <- str_replace_all(p3m_c,"penetrationp3m.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(p3m_c)) {
  dt2[p3m_c[i]] <- str_replace_all(dt2[[p3m_c[i]]],"^Yes$",p3m_c_names[i])
  dt2[p3m_c[i]] <- str_replace_all(dt2[[p3m_c[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,p3m_c,c(p3m_c),sep="|")
xx <- select(xx,p3m_c)
xx <- data.table::data.table(PenetrationP3M = str_replace_all(xx[["p3m_c"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))
dt2 <- bind_cols(dt2,xx)


dt2$PenetrationP3M <- dt2$PenetrationP3M %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "PenetrationP3M", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`PenetrationP3M`[dt2$`PenetrationP3M` == "NA"] <- ""

### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPPenetrationP3M"="PenetrationP3M")

dt2 <- select(dt2,-contains("penetrationp3m.")) ### Drop penetrationp3m variable

### base check
dplyr::if_else(dt2$BSPPenetrationP3M != "",1,0) %>% plyr::count()


# Adding SATA questions [PenetrationP4W] ---------------------------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

p4w_c <- colnames(select(dt2,contains("penetrationp4w")));p4w_c
p4w_c_names <- str_replace_all(p4w_c,"penetrationp4w.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(p4w_c)) {
  dt2[p4w_c[i]] <- str_replace_all(dt2[[p4w_c[i]]],"^Yes$",p4w_c_names[i])
  dt2[p4w_c[i]] <- str_replace_all(dt2[[p4w_c[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,p4w_c,c(p4w_c),sep="|")
xx <- select(xx,p4w_c)
xx <- data.table::data.table(PenetrationP4W = str_replace_all(xx[["p4w_c"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))
dt2 <- bind_cols(dt2,xx)


dt2$PenetrationP4W <- dt2$PenetrationP4W %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "PenetrationP4W", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`PenetrationP4W`[dt2$`PenetrationP4W` == "NA"] <- ""

### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPPenetrationP4W"="PenetrationP4W")

dt2 <- select(dt2,-contains("penetrationp4w.")) ### Drop penetrationp4w variable

### base check
dplyr::if_else(dt2$BSPPenetrationP4W != "",1,0) %>% plyr::count()


# Adding SATA questions [Consideration] ----------------------------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

consid_c <- colnames(select(dt2,contains("consideration.")));consid_c
consid_c_names <- str_replace_all(consid_c,"consideration.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(consid_c)) {
  dt2[consid_c[i]] <- str_replace_all(dt2[[consid_c[i]]],"^Yes$",consid_c_names[i])
  dt2[consid_c[i]] <- str_replace_all(dt2[[consid_c[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,consid_c,c(consid_c),sep="|")
xx <- select(xx,consid_c)
xx <- data.table::data.table(Consideration = str_replace_all(xx[["consid_c"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$Consideration <- dt2$Consideration %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "Consideration", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`Consideration`[dt2$`Consideration` == "NA"] <- ""

### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPConsideration"="Consideration")

dt2 <- select(dt2,-contains("Consideration.")) ### Drop consideration


### base check
dplyr::if_else(dt2$BSPConsideration != "",1,0) %>% plyr::count()

# Adding SATA questions [Considerationset] -------------------------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

consid_c <- colnames(select(dt2,contains("considerationset.")));consid_c
consid_c_names <- str_replace_all(consid_c,"considerationset.","") %>% str_replace_all("\\."," ")


#changing yes to value labels and no to blank

for (i in 1:length(consid_c)) {
  dt2[consid_c[i]] <- str_replace_all(dt2[[consid_c[i]]],"^Yes$",consid_c_names[i])
  dt2[consid_c[i]] <- str_replace_all(dt2[[consid_c[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,consid_c,c(consid_c),sep="|")
xx <- select(xx,consid_c)
xx <- data.table::data.table(Considerationset = str_replace_all(xx[["consid_c"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$Considerationset <- dt2$Considerationset %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "Considerationset", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`Considerationset`[dt2$`Considerationset` == "NA"] <- ""

### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPConsiderationset"="Considerationset")

dt2 <- select(dt2,-contains("Considerationset.")) ### Drop considerationset


### base check
dplyr::if_else(dt2$BSPConsiderationset != "",1,0) %>% plyr::count()


# Adding SATA questions [awarenesspamperssubbrands] ----------------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("awarenesspamperssubbrands.")));sataq
sataq_names <- str_replace_all(sataq,"awarenesspamperssubbrands.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(AwarenessPampersSubbrands = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$AwarenessPampersSubbrands <- dt2$AwarenessPampersSubbrands %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "AwarenessPampersSubbrands", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`AwarenessPampersSubbrands`[dt2$`AwarenessPampersSubbrands` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPAwarenessPampersSubbrands"="AwarenessPampersSubbrands")

dt2 <- select(dt2,-contains("awarenesspamperssubbrands.")) ### Drop awarenesspamperssubbrands


### base check
dplyr::if_else(dt2$BSPAwarenessPampersSubbrands != "",1,0) %>% plyr::count()


# Adding SATA questions [penetrationpamperssubbrandsp3m] -----------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("penetrationpamperssubbrandsp3m.")));sataq
sataq_names <- str_replace_all(sataq,"penetrationpamperssubbrandsp3m.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(PenetrationPampersSubbrandsP3M = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$PenetrationPampersSubbrandsP3M <- dt2$PenetrationPampersSubbrandsP3M %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "PenetrationPampersSubbrandsP3M", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`PenetrationPampersSubbrandsP3M`[dt2$`PenetrationPampersSubbrandsP3M` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPPenetrationPampersSubbrandsP3M"="PenetrationPampersSubbrandsP3M")

dt2 <- select(dt2,-contains("penetrationpamperssubbrandsp3m.")) ### Drop PenetrationpampersSubbrandsP3M


### base check
dplyr::if_else(dt2$BSPPenetrationPampersSubbrandsP3M != "",1,0) %>% plyr::count()


# Adding SATA questions [penetrationpamperssubbrandsp4w] -----------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("penetrationpamperssubbrandsp4w.")));sataq
sataq_names <- str_replace_all(sataq,"penetrationpamperssubbrandsp4w.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(PenetrationPampersSubbrandsP4W = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$PenetrationPampersSubbrandsP4W <- dt2$PenetrationPampersSubbrandsP4W %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "PenetrationPampersSubbrandsP4W", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`PenetrationPampersSubbrandsP4W`[dt2$`PenetrationPampersSubbrandsP4W` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPPenetrationPampersSubbrandsP4W"="PenetrationPampersSubbrandsP4W")

dt2 <- select(dt2,-contains("penetrationpamperssubbrandsp4w.")) ### Drop PenetrationpampersSubbrandsP4W


### base check
dplyr::if_else(dt2$BSPPenetrationPampersSubbrandsP4W != "",1,0) %>% plyr::count()


# Adding SATA questions [considerationpampers] -----------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("considerationpampers.")));sataq
sataq_names <- str_replace_all(sataq,"considerationpampers.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(ConsiderationPampers = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$ConsiderationPampers <- dt2$ConsiderationPampers %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "ConsiderationPampers", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`ConsiderationPampers`[dt2$`ConsiderationPampers` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPConsiderationPampers"="ConsiderationPampers")

dt2 <- select(dt2,-contains("considerationpampers.")) ### Drop ConsiderationpampersSubbrandsp7d

### base check
dplyr::if_else(dt2$BSPConsiderationPampers != "",1,0) %>% plyr::count()


# Adding SATA questions [messagerecall1pampers] ---------------------------------

colnames(dt2) <- colnames(dt2) %>% str_replace_all("messagerecall1.pampers","messagerecall1pampers")

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("messagerecall1pampers.")));sataq
sataq_names <- str_replace_all(sataq,"messagerecall1pampers.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(MessageRecall1Pampers = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$MessageRecall1Pampers <- dt2$MessageRecall1Pampers %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "MessageRecall1Pampers", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`MessageRecall1Pampers`[dt2$`MessageRecall1Pampers` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPMessageRecall1Pampers"="MessageRecall1Pampers")

dt2 <- select(dt2,-contains("messagerecall1pampers.")) ### Drop MessageRecallHuggies

### base check
dplyr::if_else(dt2$BSPMessageRecall1Pampers != "",1,0) %>% plyr::count()


# Adding SATA questions [messagerecall2pampers] ---------------------------------

colnames(dt2) <- colnames(dt2) %>% str_replace_all("messagerecall2.pampers","messagerecall2pampers")

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("messagerecall2pampers.")));sataq
sataq_names <- str_replace_all(sataq,"messagerecall2pampers.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(MessageRecall2Pampers = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$MessageRecall2Pampers <- dt2$MessageRecall2Pampers %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "MessageRecall2Pampers", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`MessageRecall2Pampers`[dt2$`MessageRecall2Pampers` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPMessageRecall2Pampers"="MessageRecall2Pampers")

dt2 <- select(dt2,-contains("messagerecall2pampers.")) ### Drop MessageRecallHuggies

### base check
dplyr::if_else(dt2$BSPMessageRecall2Pampers != "",1,0) %>% plyr::count()


# Adding SATA questions [messagerecall3pampers] ---------------------------------

colnames(dt2) <- colnames(dt2) %>% str_replace_all("messagerecall3.pampers","messagerecall3pampers")
colnames(dt2) <- colnames(dt2) %>% str_replace_all("messagerecall3.pameprs","messagerecall3pampers")

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("messagerecall3pampers.")));sataq
sataq_names <- str_replace_all(sataq,"messagerecall3pampers.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(MessageRecall3Pampers = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$MessageRecall3Pampers <- dt2$MessageRecall3Pampers %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "MessageRecall3Pampers", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`MessageRecall3Pampers`[dt2$`MessageRecall3Pampers` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPMessageRecall3Pampers"="MessageRecall3Pampers")

dt2 <- select(dt2,-contains("messagerecall3pampers.")) ### Drop MessageRecallHuggies

### base check
dplyr::if_else(dt2$BSPMessageRecall3Pampers != "",1,0) %>% plyr::count()


# Adding SATA questions [messagerecall4huggies] ---------------------------------

colnames(dt2) <- colnames(dt2) %>% str_replace_all("messagerecall4.huggies","messagerecall4huggies")

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("messagerecall4huggies.")));sataq
sataq_names <- str_replace_all(sataq,"messagerecall4huggies.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(MessageRecall4Huggies = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$MessageRecall4Huggies <- dt2$MessageRecall4Huggies %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "MessageRecall4Huggies", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`MessageRecall4Huggies`[dt2$`MessageRecall4Huggies` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPMessageRecall4Huggies"="MessageRecall4Huggies")

dt2 <- select(dt2,-contains("messagerecall4huggies.")) ### Drop MessageRecallHuggies

### base check
dplyr::if_else(dt2$BSPMessageRecall4Huggies != "",1,0) %>% plyr::count()


# Adding SATA questions [ContentPlatforms] -------------------------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("ContentPlatforms."),-contains("other.specify.other")));sataq
sataq_names <- str_replace_all(sataq,"contentplatforms.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(ContentPlatforms = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$ContentPlatforms <- dt2$ContentPlatforms %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "ContentPlatforms", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`ContentPlatforms`[dt2$`ContentPlatforms` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPContentPlatforms"="ContentPlatforms")

dt2 <- select(dt2,-contains("contentplatforms.")) ### Drop MessageRecallPampers5

# Adding SATA questions [equityattributes.1] -----------------------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("equityattributes.1.")));sataq
sataq_names <- str_replace_all(sataq,"equityattributes.1.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(equityattributes1 = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$equityattributes1 <- dt2$equityattributes1 %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "equityattributes1", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`equityattributes1`[dt2$`equityattributes1` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPequityattributes1"="equityattributes1")

dt2 <- select(dt2,-contains("equityattributes.1.")) ### Drop equityattributes.1


### base check
dplyr::if_else(dt2$BSPequityattributes1 != "",1,0) %>% plyr::count()

# Adding SATA questions [equityattributes.2] -----------------------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("equityattributes.2.")));sataq
sataq_names <- str_replace_all(sataq,"equityattributes.2.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(equityattributes2 = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$equityattributes2 <- dt2$equityattributes2 %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "equityattributes2", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`equityattributes2`[dt2$`equityattributes2` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPequityattributes2"="equityattributes2")

dt2 <- select(dt2,-contains("equityattributes.2.")) ### Drop equityattributes.2

### base check
dplyr::if_else(dt2$BSPequityattributes2 != "",1,0) %>% plyr::count()


# Adding SATA questions [equityattributes.3] -----------------------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("equityattributes.3.")));sataq
sataq_names <- str_replace_all(sataq,"equityattributes.3.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(equityattributes3 = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$equityattributes3 <- dt2$equityattributes3 %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "equityattributes3", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`equityattributes3`[dt2$`equityattributes3` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPequityattributes3"="equityattributes3")

dt2 <- select(dt2,-contains("equityattributes.3")) ### Drop equityattributes.3

### base check
dplyr::if_else(dt2$BSPequityattributes3 != "",1,0) %>% plyr::count()

# Adding SATA questions [equityattributes.4] -----------------------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("equityattributes.4.")));sataq
sataq_names <- str_replace_all(sataq,"equityattributes.4.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(equityattributes4 = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$equityattributes4 <- dt2$equityattributes4 %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "equityattributes4", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`equityattributes4`[dt2$`equityattributes4` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPequityattributes4"="equityattributes4")

dt2 <- select(dt2,-contains("equityattributes.4.")) ### Drop equityattributes.4

### base check
dplyr::if_else(dt2$BSPequityattributes4 != "",1,0) %>% plyr::count()


# Adding SATA questions [equityattributes.5] -----------------------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("equityattributes.5.")));sataq
sataq_names <- str_replace_all(sataq,"equityattributes.5.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(equityattributes5 = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$equityattributes5 <- dt2$equityattributes5 %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "equityattributes5", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`equityattributes5`[dt2$`equityattributes5` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPequityattributes5"="equityattributes5")

dt2 <- select(dt2,-contains("equityattributes.5.")) ### Drop equityattributes.5

### base check
dplyr::if_else(dt2$BSPequityattributes5 != "",1,0) %>% plyr::count()

# Adding SATA questions [equityattributes.6] -----------------------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("equityattributes.6.")));sataq
sataq_names <- str_replace_all(sataq,"equityattributes.6.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(equityattributes6 = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$equityattributes6 <- dt2$equityattributes6 %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "equityattributes6", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`equityattributes6`[dt2$`equityattributes6` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPequityattributes6"="equityattributes6")

dt2 <- select(dt2,-contains("equityattributes.6.")) ### Drop equityattributes.6


### base check
dplyr::if_else(dt2$BSPequityattributes6 != "",1,0) %>% plyr::count()

# Adding SATA questions [equityattributes.7] -----------------------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("equityattributes.7.")));sataq
sataq_names <- str_replace_all(sataq,"equityattributes.7.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(equityattributes7 = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$equityattributes7 <- dt2$equityattributes7 %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "equityattributes7", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`equityattributes7`[dt2$`equityattributes7` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPequityattributes7"="equityattributes7")

dt2 <- select(dt2,-contains("equityattributes.7.")) ### Drop equityattributes.7


### base check
dplyr::if_else(dt2$BSPequityattributes7 != "",1,0) %>% plyr::count()

# Adding SATA questions [equityattributes.8] -----------------------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("equityattributes.8.")));sataq
sataq_names <- str_replace_all(sataq,"equityattributes.8.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(equityattributes8 = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$equityattributes8 <- dt2$equityattributes8 %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "equityattributes8", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`equityattributes8`[dt2$`equityattributes8` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPequityattributes8"="equityattributes8")

dt2 <- select(dt2,-contains("equityattributes.8.")) ### Drop equityattributes.8


### base check
dplyr::if_else(dt2$BSPequityattributes8 != "",1,0) %>% plyr::count()


# Adding SATA questions [equityattributes.9] -----------------------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("equityattributes.9.")));sataq
sataq_names <- str_replace_all(sataq,"equityattributes.9.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(equityattributes9 = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$equityattributes9 <- dt2$equityattributes9 %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "equityattributes9", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`equityattributes9`[dt2$`equityattributes9` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPequityattributes9"="equityattributes9")

dt2 <- select(dt2,-contains("equityattributes.9.")) ### Drop equityattributes.9


### base check
dplyr::if_else(dt2$BSPequityattributes9 != "",1,0) %>% plyr::count()



# Adding SATA questions [equityattributes.10] -----------------------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("equityattributes.10.")));sataq
sataq_names <- str_replace_all(sataq,"equityattributes.10.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(equityattributes10 = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$equityattributes10 <- dt2$equityattributes10 %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "equityattributes10", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`equityattributes10`[dt2$`equityattributes10` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPequityattributes10"="equityattributes10")

dt2 <- select(dt2,-contains("equityattributes.10.")) ### Drop equityattributes.10


### base check
dplyr::if_else(dt2$BSPequityattributes10 != "",1,0) %>% plyr::count()


# Adding SATA questions [store] -----------------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("store.")));sataq
sataq_names <- str_replace_all(sataq,"store.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(Store  = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$Store  <- dt2$Store  %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "Store", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`Store`[dt2$`Store` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPStore"="Store")

dt2 <- select(dt2,-contains("store.")) ### Drop ConsiderationhuggiesSubbrandsp7d

### base check
dplyr::if_else(dt2$BSPStore != "",1,0) %>% plyr::count()


# Adding SATA questions [useofeachplatformtiktok] -----------------------------

colnames(dt2) <- colnames(dt2) %>% str_replace_all("useofeachplatform\\.","useofeachplatform")
colnames(dt2) <- colnames(dt2) %>% str_replace_all("useofeachplatformsmart\\.tv","useofeachplatformsmarttv.")
colnames(dt2) <- colnames(dt2) %>% str_replace_all("useofeachplatformother\\.specify","useofeachplatformotherspecify")

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("useofeachplatformtiktok."),-contains("other.specify.other")));sataq
sataq_names <- str_replace_all(sataq,"useofeachplatformtiktok.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(UseOfEachPlatformTiktok  = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$UseOfEachPlatformTiktok  <- dt2$UseOfEachPlatformTiktok  %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "UseOfEachPlatformTiktok", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`UseOfEachPlatformTiktok`[dt2$`UseOfEachPlatformTiktok` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPUseOfEachPlatformTiktok"="UseOfEachPlatformTiktok")

dt2 <- select(dt2,-contains("useofeachplatformtiktok.")) ### Drop ConsiderationhuggiesSubbrandsp7d

### base check
dplyr::if_else(dt2$BSPUseOfEachPlatformTiktok != "",1,0) %>% plyr::count()


# Adding SATA questions [useofeachplatforminstagram] ---------------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("useofeachplatforminstagram."),-contains("other.specify.other")));sataq
sataq_names <- str_replace_all(sataq,"useofeachplatforminstagram.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(UseOfEachPlatformInstagram  = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$UseOfEachPlatformInstagram  <- dt2$UseOfEachPlatformInstagram  %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "UseOfEachPlatformInstagram", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`UseOfEachPlatformInstagram`[dt2$`UseOfEachPlatformInstagram` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPUseOfEachPlatformInstagram"="UseOfEachPlatformInstagram")

dt2 <- select(dt2,-contains("useofeachplatforminstagram.")) ### Drop ConsiderationhuggiesSubbrandsp7d

### base check
dplyr::if_else(dt2$BSPUseOfEachPlatformInstagram != "",1,0) %>% plyr::count()


# Adding SATA questions [useofeachplatformfacebook] ---------------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("useofeachplatformfacebook."),-contains("other.specify.other")));sataq
sataq_names <- str_replace_all(sataq,"useofeachplatformfacebook.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(UseOfEachPlatformFacebook  = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$UseOfEachPlatformFacebook  <- dt2$UseOfEachPlatformFacebook  %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "UseOfEachPlatformFacebook", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`UseOfEachPlatformFacebook`[dt2$`UseOfEachPlatformFacebook` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPUseOfEachPlatformFacebook"="UseOfEachPlatformFacebook")

dt2 <- select(dt2,-contains("useofeachplatformfacebook.")) ### Drop ConsiderationhuggiesSubbrandsp7d

### base check
dplyr::if_else(dt2$BSPUseOfEachPlatformFacebook != "",1,0) %>% plyr::count()


# Adding SATA questions [useofeachplatformyoutube] ---------------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("useofeachplatformyoutube."),-contains("other.specify.other")));sataq
sataq_names <- str_replace_all(sataq,"useofeachplatformyoutube.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(UseOfEachPlatformYouTube  = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$UseOfEachPlatformYouTube  <- dt2$UseOfEachPlatformYouTube  %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "UseOfEachPlatformYouTube", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`UseOfEachPlatformYouTube`[dt2$`UseOfEachPlatformYouTube` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPUseOfEachPlatformYouTube"="UseOfEachPlatformYouTube")

dt2 <- select(dt2,-contains("useofeachplatformyoutube.")) ### Drop ConsiderationhuggiesSubbrandsp7d

### base check
dplyr::if_else(dt2$BSPUseOfEachPlatformYouTube != "",1,0) %>% plyr::count()


# Adding SATA questions [useofeachplatformdstv] --------------------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("useofeachplatformdstv."),-contains("other.specify.other")));sataq
sataq_names <- str_replace_all(sataq,"useofeachplatformdstv.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(UseOfEachPlatformDSTV  = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$UseOfEachPlatformDSTV  <- dt2$UseOfEachPlatformDSTV  %>% str_replace_all("\\|NA","")

dt2 <- splitstackshape::cSplit(dt2, "UseOfEachPlatformDSTV", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`UseOfEachPlatformDSTV`[dt2$`UseOfEachPlatformDSTV` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPUseOfEachPlatformDSTV"="UseOfEachPlatformDSTV")

dt2 <- select(dt2,-contains("useofeachplatformdstv.")) ### Drop ConsiderationhuggiesSubbrandsp7d

### base check
dplyr::if_else(dt2$BSPUseOfEachPlatformDSTV != "",1,0) %>% plyr::count()



# Adding SATA questions [useofeachplatformsmarttv] -----------------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("useofeachplatformsmarttv."),-contains("other.specify.other")));sataq
sataq_names <- str_replace_all(sataq,"useofeachplatformsmarttv.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(UseOfEachPlatformSmartTV  = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$UseOfEachPlatformSmartTV  <- dt2$UseOfEachPlatformSmartTV  %>% str_replace_all("\\|NA","")


dt2 <- splitstackshape::cSplit(dt2, "UseOfEachPlatformSmartTV", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`UseOfEachPlatformSmartTV`[dt2$`UseOfEachPlatformSmartTV` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPUseOfEachPlatformSmartTV"="UseOfEachPlatformSmartTV")

dt2 <- select(dt2,-contains("useofeachplatformsmarttv.")) ### Drop ConsiderationhuggiesSubbrandsp7d

### base check
dplyr::if_else(dt2$BSPUseOfEachPlatformSmartTV != "",1,0) %>% plyr::count()


# Adding SATA questions [pantsdriver] -----------------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("pantsdriver."),-contains("other.specify.other")));sataq
sataq_names <- str_replace_all(sataq,"pantsdriver.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(PantsDriver  = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$PantsDriver  <- dt2$PantsDriver  %>% str_replace_all("\\|NA","")


dt2 <- splitstackshape::cSplit(dt2, "PantsDriver", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`PantsDriver`[dt2$`PantsDriver` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPPantsDriver"="PantsDriver")

dt2 <- select(dt2,-contains("pantsdriver.")) ### Drop ConsiderationhuggiesSubbrandsp7d

### base check
dplyr::if_else(dt2$BSPPantsDriver != "",1,0) %>% plyr::count()


# Adding SATA questions [pantsloyalty] -----------------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("pantsloyalty."),-contains("other.specify.other")));sataq
sataq_names <- str_replace_all(sataq,"pantsloyalty.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(PantsLoyalty  = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$PantsLoyalty  <- dt2$PantsLoyalty  %>% str_replace_all("\\|NA","")


dt2 <- splitstackshape::cSplit(dt2, "PantsLoyalty", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`PantsLoyalty`[dt2$`PantsLoyalty` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPPantsLoyalty"="PantsLoyalty")

dt2 <- select(dt2,-contains("pantsloyalty.")) ### Drop ConsiderationhuggiesSubbrandsp7d

### base check
dplyr::if_else(dt2$BSPPantsLoyalty != "",1,0) %>% plyr::count()


# Adding SATA questions [pantsbarriers] -----------------------------

dt2 <- data.frame(dt2) ### Convert to data.frame for transformations to take place with ease

sataq <- colnames(select(dt2,contains("pantsbarriers."),-contains("other.specify.other")));sataq
sataq_names <- str_replace_all(sataq,"pantsbarriers.","") %>% str_replace_all("\\."," ")

#changing yes to value labels and no to blank

for (i in 1:length(sataq)) {
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^Yes$",sataq_names[i])
  dt2[sataq[i]] <- str_replace_all(dt2[[sataq[i]]],"^No$","")
}

#Creation of a single variable for spontaneous split with |

xx <- unite(dt2,sataq,c(sataq),sep="|")
xx <- select(xx,sataq)
xx <- data.table::data.table(PantsBarriers  = str_replace_all(xx[["sataq"]],"\\|{2,}","\\|") %>%
                               str_replace_all("\\|$","") %>%
                               str_replace_all("^\\|",""))

dt2 <- bind_cols(dt2,xx)

dt2$PantsBarriers  <- dt2$PantsBarriers  %>% str_replace_all("\\|NA","")


dt2 <- splitstackshape::cSplit(dt2, "PantsBarriers", sep="|",type.convert = "character", drop = F)

### convert NA to blank
dt2$`PantsBarriers`[dt2$`PantsBarriers` == "NA"] <- ""


### Renaming the original variable that will be used for aligning bases
dt2 <- dplyr::rename(dt2,"BSPPantsBarriers"="PantsBarriers")

dt2 <- select(dt2,-contains("pantsbarriers.")) ### Drop ConsiderationhuggiesSubbrandsp7d

### base check
dplyr::if_else(dt2$BSPPantsBarriers != "",1,0) %>% plyr::count()

# Adding OPEN ENDED questions [valueperceptionfeatures] ------------------------

# dt2xopen <- dt2
# dt2 <- dt2xopen

colnames(select(dt2,contains("valueperceptionfeatures")))

dt2 <- dt2 %>% unite(ValuePerceptionFeatures,"valueperceptionfeatures.1":"valueperceptionfeatures.5", sep = "|", remove = F)
dt2$ValuePerceptionFeatures <- dt2$ValuePerceptionFeatures %>% str_replace_all("(\\|NA){1,}","") %>% str_replace_all("\\|{2,}","\\|") %>% str_replace_all("^\\|NA","") %>% str_replace_all("\\|$","") %>% str_replace_all("\\|NA\\|","|") %>% str_replace_all("NA\\|","") %>% str_replace_all("^\\|","") %>% str_replace_all("\\|NA","") %>% str_replace_all("NA","")

head(dt2$ValuePerceptionFeatures)

### Creating an original variable that will be used for aligning bases

dt2$BSPValuePerceptionFeatures <- dt2$ValuePerceptionFeatures     

### convert NA to blank
dt2$`ValuePerceptionFeatures`[dt2$`ValuePerceptionFeatures` == "NA"] <- ""

dt2 <- select(dt2,-contains("valueperceptionfeatures.")) ### Drop sata variables

### base check
dplyr::if_else(dt2$BSPValuePerceptionFeatures != "",1,0) %>% plyr::count()


# Adding OPEN ENDED questions [valueperceptionnew] -----------------------------

# dt2xopen <- dt2
# dt2 <- dt2xopen

colnames(select(dt2,contains("valueperceptionnew")))

dt2 <- dt2 %>% unite(ValuePerceptionNEW,"valueperceptionnew.1":"valueperceptionnew.4", sep = "|", remove = F)
dt2$ValuePerceptionNEW <- dt2$ValuePerceptionNEW %>% str_replace_all("(\\|NA){1,}","") %>% str_replace_all("\\|{2,}","\\|") %>% str_replace_all("^\\|NA","") %>% str_replace_all("\\|$","") %>% str_replace_all("\\|NA\\|","|") %>% str_replace_all("NA\\|","") %>% str_replace_all("^\\|","") %>% str_replace_all("\\|NA","") %>% str_replace_all("NA","")

head(dt2$ValuePerceptionNEW)

### Creating an original variable that will be used for aligning bases

dt2$BSPValuePerceptionNEW <- dt2$ValuePerceptionNEW     

### convert NA to blank
dt2$`ValuePerceptionNEW`[dt2$`ValuePerceptionNEW` == "NA"] <- ""

dt2 <- select(dt2,-contains("valueperceptionnew.")) ### Drop sata variables

### base check
dplyr::if_else(dt2$BSPValuePerceptionNEW != "",1,0) %>% plyr::count()

# Adding OPEN ENDED questions [pamperspremiumrecall] ---------------------------

# dt2xopen <- dt2
# dt2 <- dt2xopen

colnames(select(dt2,contains("pamperspremiumrecall")))

dt2 <- dt2 %>% unite(PampersPremiumRecall,"pamperspremiumrecall.1":"pamperspremiumrecall.4", sep = "|", remove = F)
dt2$PampersPremiumRecall <- dt2$PampersPremiumRecall %>% str_replace_all("(\\|NA){1,}","") %>% str_replace_all("\\|{2,}","\\|") %>% str_replace_all("^\\|NA","") %>% str_replace_all("\\|$","") %>% str_replace_all("\\|NA\\|","|") %>% str_replace_all("NA\\|","") %>% str_replace_all("^\\|","") %>% str_replace_all("\\|NA","") %>% str_replace_all("NA","")

head(dt2$PampersPremiumRecall)

### Creating an original variable that will be used for aligning bases

dt2$BSPPampersPremiumRecall <- dt2$PampersPremiumRecall     

### convert NA to blank
dt2$`PampersPremiumRecall`[dt2$`PampersPremiumRecall` == "NA"] <- ""

dt2 <- select(dt2,-contains("pamperspremiumrecall.")) ### Drop sata variables

### base check
dplyr::if_else(dt2$BSPPampersPremiumRecall != "",1,0) %>% plyr::count()


# Adding OPEN ENDED questions [pantsincidencebrands] ---------------------------

# dt2xopen <- dt2
# dt2 <- dt2xopen

colnames(select(dt2,contains("pantsincidencebrands")))

dt2 <- dt2 %>% unite(PantsIncidenceBrands,"pantsincidencebrands.1":"pantsincidencebrands.2", sep = "|", remove = F)
dt2$PantsIncidenceBrands <- dt2$PantsIncidenceBrands %>% str_replace_all("(\\|NA){1,}","") %>% str_replace_all("\\|{2,}","\\|") %>% str_replace_all("^\\|NA","") %>% str_replace_all("\\|$","") %>% str_replace_all("\\|NA\\|","|") %>% str_replace_all("NA\\|","") %>% str_replace_all("^\\|","") %>% str_replace_all("\\|NA","") %>% str_replace_all("NA","")

head(dt2$PantsIncidenceBrands)

### Creating an original variable that will be used for aligning bases

dt2$BSPPantsIncidenceBrands <- dt2$PantsIncidenceBrands     

### convert NA to blank
dt2$`PantsIncidenceBrands`[dt2$`PantsIncidenceBrands` == "NA"] <- ""

dt2 <- select(dt2,-contains("pantsincidencebrands.")) ### Drop sata variables

### base check
dplyr::if_else(dt2$BSPPantsIncidenceBrands != "",1,0) %>% plyr::count()


# Adding OPEN ENDED questions [pamperskolrecall] -------------------------------

# dt2xopen <- dt2
# dt2 <- dt2xopen

colnames(select(dt2,contains("pamperskolrecall")))

dt2 <- dt2 %>% unite(PampersKOLrecall,"pamperskolrecall.1":"pamperskolrecall.3", sep = "|", remove = F)
dt2$PampersKOLrecall <- dt2$PampersKOLrecall %>% str_replace_all("(\\|NA){1,}","") %>% str_replace_all("\\|{2,}","\\|") %>% str_replace_all("^\\|NA","") %>% str_replace_all("\\|$","") %>% str_replace_all("\\|NA\\|","|") %>% str_replace_all("NA\\|","") %>% str_replace_all("^\\|","") %>% str_replace_all("\\|NA","") %>% str_replace_all("NA","")

head(dt2$PampersKOLrecall)

### Creating an original variable that will be used for aligning bases

dt2$BSPPampersKOLrecall <- dt2$PampersKOLrecall     

### convert NA to blank
dt2$`PampersKOLrecall`[dt2$`PampersKOLrecall` == "NA"] <- ""

dt2 <- select(dt2,-contains("pamperskolrecall.")) ### Drop sata variables

### base check
dplyr::if_else(dt2$BSPPampersKOLrecall != "",1,0) %>% plyr::count()

# Adding Equity scores ----------------------------------------------------

equity1 <- readxl:: read_xlsx("../../Client Facing/GP_PG_SA_Baby Care_Feb'26 Data_2026-03-08.xlsx",sheet = "Equity Scores", .name_repair = make.unique)

#equity1 <- readxl:: read_xlsx("D:/Geopoll Dropbox/Account Management - ops/P&G/23-24 FY/South Africa/BABYCARE TRACKER/9. Data/November'23/Client Facing/GP_PG_SA_Baby Care_February24 Data_2024-02-28.xlsx",sheet = "Equity Scores", .name_repair = make.unique)

yy <- data.table(mon_cur = equity1$`Feb'26`, Brand = equity1$Brand)

yy$count <- round(yy$mon_cur*200.0, digits = 0)
sum(yy$count[1:8])

brandx <- as.data.frame(NULL)
brandy <- as.data.frame(NULL)
for(j in 1:7){
  brandx <- data.table(value = rep(yy$Brand[j],yy$count[j]))
  brandy <- rbind(brandy,brandx)}

eqty <- data.frame(variable = character(),month_year = character())

eqty <- data.table(surveyid = c((nrow(eqty)+1):(nrow(eqty)+200)))

new_id = 20260200

eqty <- eqty %>% dplyr::mutate(id = row_number())
eqty$surveyid <- 0
eqty$surveyid <- eqty$id + new_id
eqty$id <- NULL

eqty$mode <- "Mobile Web"
eqty$country <- "South Africa"
eqty$year <- "2026"
eqty$month <- "February"
eqty$month_year <- "February'26"
eqty$variable <- "EquityScores"

eqty <- bind_cols(eqty,brandy)


# Stacking data ----------------------------------------------------------------

dt2$country <- "South Africa"

dt3 <- reshape2::melt(dt2, id = c("surveyid","mode","country","year","month","month_year","age","birthyear","gender"))


# Merging Equity scores data with Stacked Data ----------------------------

dt3 <- plyr::rbind.fill(dt3, eqty)

### Replacements on split columns to have one name only

dt3$variable <- dt3$variable %>% str_replace_all(c(
"TotalSpontaneousBrandAwareness_[0-9+]"="TotalSpontaneousBrandAwareness",
"TotalSpontaneousBrandADAwareness_[0-9+]"="TotalSpontaneousBrandADAwareness",
"AidedBrandAwareness_[0-9+]"="AidedBrandAwareness",
"AidedBrandADAwareness_[0-9+]"="AidedBrandADAwareness",
"PenetrationP4W_[0-9+]"="PenetrationP4W",
"PenetrationP3M_[0-9+]"="PenetrationP3M",
"Consideration_[0-9+]"="Consideration",
"Considerationset_[0-9+]"="Considerationset",
"AwarenessCuddlersSubbrands_[0-9+]"="AwarenessCuddlersSubbrands","AwarenessHuggiesSubbrands_[0-9+]"="AwarenessHuggiesSubbrands",
"AwarenessPampersSubbrands_[0-9+]"="AwarenessPampersSubbrands",
"AwarenessRetailSubbrands_[0-9+]"="AwarenessRetailSubbrands","PenetrationCuddlersSubbrandsP4W_[0-9+]"="PenetrationCuddlersSubbrandsP4W", 
"PenetrationHuggiesSubbrandsP4W_[0-9+]"="PenetrationHuggiesSubbrandsP4W", 
"PenetrationPampersSubbrandsP4W_[0-9+]"="PenetrationPampersSubbrandsP4W", 
"PenetrationClicksSubbrandsP4W_[0-9+]"="PenetrationClicksSubbrandsP4W", 
"PenetrationLoviesSubbrandsP4W_[0-9+]"="PenetrationLoviesSubbrandsP4W", 
"PenetrationRetailSubbrandsP4W_[0-9+]"="PenetrationRetailSubbrandsP4W", 
"PenetrationCuddlersSubbrandsP3M_[0-9+]"="PenetrationCuddlersSubbrandsP3M", 
"PenetrationHuggiesSubbrandsP3M_[0-9+]"="PenetrationHuggiesSubbrandsP3M", 
"PenetrationPampersSubbrandsP3M_[0-9+]"="PenetrationPampersSubbrandsP3M", 
"PenetrationRetailSubbrandsP3M_[0-9+]"="PenetrationRetailSubbrandsP3M", 
"ConsiderationCuddlers_[0-9+]"="ConsiderationCuddlers", 
"ConsiderationHuggies_[0-9+]"="ConsiderationHuggies", 
"ConsiderationPampers_[0-9+]"="ConsiderationPampers", 
"ConsiderationRetailbrands_[0-9+]"="ConsiderationRetailbrands",
"PenetrationP7D_[0-9+]"="PenetrationP7D",
"PenetrationCuddlersSubbrandsP7D_[0-9+]"="PenetrationCuddlersSubbrandsP7D", 
"PenetrationHuggiesSubbrandsP7D_[0-9+]"="PenetrationHuggiesSubbrandsP7D", 
"PenetrationPampersSubbrandsP7D_[0-9+]"="PenetrationPampersSubbrandsP7D", 
"PenetrationRetailSubbrandsP7D_[0-9+]"="PenetrationRetailSubbrandsP7D",
"Descriptionchallenge_[0-9+]"="Descriptionchallenge",
"equityattributes1_[0-9+]"="equityattributes1","equityattributes2_[0-9+]"="equityattributes2", 
"equityattributes3_[0-9+]"="equityattributes3","equityattributes4_[0-9+]"="equityattributes4", 
"equityattributes5_[0-9+]"="equityattributes5","equityattributes6_[0-9+]"="equityattributes6", 
"equityattributes7_[0-9+]"="equityattributes7","equityattributes8_[0-9+]"="equityattributes8", 
"equityattributes9_[0-9+]"="equityattributes9","equityattributes10_[0-9+]"="equityattributes10",
"MessageRecallHuggies_[0-9+]"="MessageRecallHuggies",
"MessageRecallHuggies2_[0-9+]"="MessageRecallHuggies2",
"MessageRecallHuggies3_[0-9+]"="MessageRecallHuggies3",
"MessageRecallHuggies4_[0-9+]"="MessageRecallHuggies4",
"MessageRecallPampers_[0-9+]"="MessageRecallPampers",
"MessageRecallPampers2_[0-9+]"="MessageRecallPampers2",
"MessageRecallPampers3_[0-9+]"="MessageRecallPampers3",
"MessageRecallPampers4_[0-9+]"="MessageRecallPampers4",
"MessageRecallPampers5_[0-9+]"="MessageRecallPampers5",
"MessageRecallPampers6_[0-9+]"="MessageRecallPampers6",
"MessageRecallLovies6_[0-9+]"="MessageRecallLovies6",
"MessageRecallpampers7_[0-9+]"="MessageRecallPampers7",
"MessageRecallpampers8_[0-9+]"="MessageRecallPampers8",
"BrandsAwareOfChange_[0-9+]"="BrandsAwareOfChange","BrandsAwareOfChange[0-9+]"="BrandsAwareOfChange",
"ChangesObserved1_[0-9+]"="ChangesObserved1",
"ChangesObserved2_[0-9+]"="ChangesObserved2","ChangesObserved3_[0-9+]"="ChangesObserved3",
"ChangesObserved4_[0-9+]"="ChangesObserved4","ChangesObserved5_[0-9+]"="ChangesObserved5",
"ChangesObserved6_[0-9+]"="ChangesObserved6","ChangesObserved7_[0-9+]"="ChangesObserved7",
"ChangesObserved8_[0-9+]"="ChangesObserved8","ChangesObserved9_[0-9+]"="ChangesObserved9",
"ChangesObserved10_[0-9+]"="ChangesObserved10","ChangesObserved11_[0-9+]"="ChangesObserved11",
"ChangesObserved12_[0-9+]"="ChangesObserved12","ChangesObserved13_[0-9+]"="ChangesObserved13",
"ChangesObserved14_[0-9+]"="ChangesObserved14","ChangesObserved15_[0-9+]"="ChangesObserved15",
"ChangesObserved16_[0-9+]"="ChangesObserved16","ChangesObserved17_[0-9+]"="ChangesObserved17",
"ChangesObserved18_[0-9+]"="ChangesObserved18","ChangesObserved19_[0-9+]"="ChangesObserved19",
"NotTriedProduct_[0-9+]"="NotTriedProduct","BrandClaims_[0-9+]"="BrandClaims",
"TotalSpontaneousLineUpsBrandAwareness_[0-9+]"="TotalSpontaneousLineUpsBrandAwareness",
"IdealNappyOE_[0-9+]"="IdealNappyOE",
"WipeUseFrequency_[0-9+]"="WipeUseFrequency",
"WipesBrandAwareness_[0-9+]"="WipesBrandAwareness",
"WipesBrandPurchase_[0-9+]"="WipesBrandPurchase",
"WipesBrandPurchaseP3M_[0-9+]"="WipesBrandPurchaseP3M",
"WipesSubBrandPurchaseP3MPampers_[0-9+]"="WipesSubBrandPurchaseP3MPampers",
"WipesSubBrandPurchaseP3MJJ_[0-9+]"="WipesSubBrandPurchaseP3MJJ",
"WipesSubBrandPurchaseP3MHuggies_[0-9+]"="WipesSubBrandPurchaseP3MHuggies",
"WipesSubBrandPurchaseP3MClicks_[0-9+]"="WipesSubBrandPurchaseP3MClicks",
"WipesSubBrandPurchaseP3MCuddlers_[0-9+]"="WipesSubBrandPurchaseP3MCuddlers",
"WipesSubBrandPurchaseP3MPigeon_[0-9+]"="WipesSubBrandPurchaseP3MPigeon",
"WipesSubBrandPurchaseP3MCherubs_[0-9+]"="WipesSubBrandPurchaseP3MCherubs",
"ValuePerception1_[0-9+]"="ValuePerception1",
"BiggestConcerns_[0-9+]"="BiggestConcerns",
"IdealPremiumNappy_[0-9+]"="IdealPremiumNappy",
"CampaignAbout_[0-9+]"="CampaignAbout",
"CampaignMessage_[0-9+]"="CampaignMessage",
"pamperssubbrandhours_[0-9+]"="pamperssubbrandhours",
"huggiessubbrandhours_[0-9+]"="huggiessubbrandhours",
"ContentPlatforms_[0-9+]"="ContentPlatforms",
"Q069INVTYPE_[0-9+]"="Q069INVTYPE",
"Q071INVAWAREPROD_[0-9+]"="Q071INVAWAREPROD",
"Q072INVTRIALPROD_[0-9+]"="Q072INVTRIALPROD",
"Q073INVSOAPRODNappies_[0-9+]"="Q073INVSOAPRODNappies",
"Q073INVSOAPRODNappies[0-9+]"="Q073INVSOAPRODNappies",
"Q074INVBENEFITPROD_[0-9+]"="Q074INVBENEFITPROD",
"Q075INVTRIALDRIVERSNappies_[0-9+]"="Q075INVTRIALDRIVERSNappies",
"Q075INVTRIALDRIVERSNappies[0-9+]"="Q075INVTRIALDRIVERSNappies",
"Q076INVTRIALBARRIERNappies_[0-9+]"="Q076INVTRIALBARRIERNappies",
"Q073INVSOAPRODPants_[0-9+]"="Q073INVSOAPRODPants",
"Q073INVSOAPRODPants[0-9+]"="Q073INVSOAPRODPants",
"Q075INVBENEFITPROD_[0-9+]"="Q075INVBENEFITPROD",
"Q075INVTRIALDRIVERSPants_[0-9+]"="Q075INVTRIALDRIVERSPants",
"Q075INVTRIALDRIVERSPants[0-9+]"="Q075INVTRIALDRIVERSPants",
"Q076INVTRIALBARRIERPants_[0-9+]"="Q076INVTRIALBARRIERPants",
"AwarenessLoviesSubbrands_[0-9+]"="AwarenessLoviesSubbrands",
"AwarenessClicksSubbrands_[0-9+]"="AwarenessClicksSubbrands",
"Store_[0-9+]"="Store",
"Store[0-9+]"="Store",
"UseOfEachPlatformTiktok_[0-9+]"="UseOfEachPlatformTiktok",
"UseOfEachPlatformInstagram_[0-9+]"="UseOfEachPlatformInstagram",
"UseOfEachPlatformFacebook_[0-9+]"="UseOfEachPlatformFacebook",
"UseOfEachPlatformYouTube_[0-9+]"="UseOfEachPlatformYouTube",
"UseOfEachPlatformYouTube[0-9+]"="UseOfEachPlatformYouTube",
"UseOfEachPlatformDSTV_[0-9+]"="UseOfEachPlatformDSTV",
"UseOfEachPlatformSmartTV_[0-9+]"="UseOfEachPlatformSmartTV",
"UseOfEachPlatformOther_[0-9+]"="UseOfEachPlatformOther",
"DiaperUsePampers_[0-9+]"="DiaperUsePampers",
"DiaperUsePampers[0-9+]"="DiaperUsePampers",
"DiaperUseHuggies_[0-9+]"="DiaperUseHuggies",
"DiaperUseHuggies[0-9+]"="DiaperUseHuggies",
"DiaperUseLovies_[0-9+]"="DiaperUseLovies",
"DiaperUseLovies[0-9+]"="DiaperUseLovies",
"DiaperUseClicks_[0-9+]"="DiaperUseClicks",
"DiaperUseClicks[0-9+]"="DiaperUseClicks",
"PooLeakageBrand_[0-9+]"="PooLeakageBrand",
"PooLeakageBrand[0-9+]"="PooLeakageBrand",
"PooLeakagePampers_[0-9+]"="PooLeakagePampers",
"PooLeakagePampers[0-9+]"="PooLeakagePampers",
"PooLeakageHuggies_[0-9+]"="PooLeakageHuggies",
"PooLeakageHuggies[0-9+]"="PooLeakageHuggies",
"PooLeakageLovies_[0-9+]"="PooLeakageLovies",
"PooLeakageLovies[0-9+]"="PooLeakageLovies",
"PooLeakageClicks_[0-9+]"="PooLeakageClicks",
"PantsDriver_[0-9+]"="PantsDriver",
"PantsLoyalty_[0-9+]"="PantsLoyalty",
"PantsBarriers_[0-9+]"="PantsBarriers",
"MessageRecall1Pampers_[0-9+]"="MessageRecall1Pampers",
"MessageRecall2Pampers_[0-9+]"="MessageRecall2Pampers",
"MessageRecall3Pampers_[0-9+]"="MessageRecall3Pampers",
"MessageRecall4Huggies_[0-9+]"="MessageRecall4Huggies",
"ValuePerceptionFeatures_[0-9+]"="ValuePerceptionFeatures",
"ValuePerceptionNEW_[0-9+]"="ValuePerceptionNEW",
"PampersPremiumRecall_[0-9+]"="PampersPremiumRecall",
"PantsIncidenceBrands_[0-9+]"="PantsIncidenceBrands",
"PampersKOLrecall_[0-9+]"="PampersKOLrecall"))

# Splitting FacedChallenge & DescriptionChallenge using PenetrationMostP3M ------------------------

#Adding PenetrationMostP3M to all responses

brandmostpur = subset(dt3, variable == 'penetrationmostp3m')
table(brandmostpur$value)
brandmostpur= brandmostpur[,c("surveyid","value")]
colnames(brandmostpur)[colnames(brandmostpur) == 'value'] <- 'PenetrationMostP3M'
brandmostpur = brandmostpur[!duplicated(brandmostpur), ]
dt3 = merge(dt3,brandmostpur,by = "surveyid", all.x = TRUE)
dt3$PenetrationMostP3M = factor(unlist(dt3$PenetrationMostP3M))
table(dt3$PenetrationMostP3M, exclude = NULL)


# Splitting Faced Challenge ------------------------------------------------

### Selecting Faced Challenge question
fchal_dai <- subset(dt3,dt3$variable == "facedchallenge")

fchal_dai <- data.table::data.table(fchal_dai)

### Diaper - Faced Challenge - Pampers ###
fchalpam <- fchal_dai[fchal_dai$PenetrationMostP3M == "Pampers",] ### Subset Pampers Only
fchalpam$variable <- "facedchallengepampers" ### Add brand name to question name

### Diaper - Faced Challenge - Huggies ###
fchalhug <- fchal_dai[fchal_dai$PenetrationMostP3M == "Huggies",] ### Subset Huggies Only
fchalhug$variable <- "facedchallengehuggies" ### Add brand name to question name

### Diaper - Faced Challenge - Cuddlers ###
fchalcud <- fchal_dai[fchal_dai$PenetrationMostP3M == "Cuddlers",] ### Subset Cuddlers Only
fchalcud$variable <- "facedchallengecuddlers" ### Add brand name to question name

### Diaper - Faced Challenge - Retailer Brand ###
fchalretb <- fchal_dai[fchal_dai$PenetrationMostP3M == "Retailer Brand",] ### Subset Retailer Brand Only
fchalretb$variable <- "facedchallengeretailerbrand" ### Add brand name to question name

### Diaper - Faced Challenge - Other ###
fchalother <- fchal_dai[fchal_dai$PenetrationMostP3M == "Other",] ### Subset Other Only
fchalother$variable <- "facedchallengepampersother" ### Add brand name to question name

fchal_daifin <- bind_rows(fchalpam,fchalhug,fchalcud,fchalretb,fchalother)

### Combine main data with the split one
dt3 <- bind_rows(dt3,fchal_daifin)


# Splitting Diaper - Challenge Description ------------------------------------------------

### Selecting Faced Challenge question
deschal_dai <- subset(dt3,dt3$variable %in% c("BSPDescriptionchallenge","Descriptionchallenge"))

deschal_dai <- data.table::data.table(deschal_dai)

### Diaper - Faced Challenge - Pampers ###
deschalpam <- deschal_dai[deschal_dai$PenetrationMostP3M == "Pampers",] ### Subset Pampers Only
deschalpam$variable[deschalpam$variable == "BSPDescriptionchallenge"] <- "BSPDescriptionchallengePampers"### Add brand name to question name [before split]
deschalpam$variable[deschalpam$variable == "Descriptionchallenge"] <- "DescriptionchallengePampers"### Add brand name to question name [after split]

### Diaper - Faced Challenge - Huggies ###
deschalhug <- deschal_dai[deschal_dai$PenetrationMostP3M == "Huggies",] ### Subset Huggies Only
deschalhug$variable[deschalhug$variable == "BSPDescriptionchallenge"] <- "BSPDescriptionchallengeHuggies"### Add brand name to question name [before split]
deschalhug$variable[deschalhug$variable == "Descriptionchallenge"] <- "DescriptionchallengeHuggies"### Add brand name to question name [after split]


### Diaper - Faced Challenge - Cuddlers ###
deschalcud <- deschal_dai[deschal_dai$PenetrationMostP3M == "Cuddlers",] ### Subset Cuddlers Only
deschalcud$variable[deschalcud$variable == "BSPDescriptionchallenge"] <- "BSPDescriptionchallengeCuddlers"### Add brand name to question name [before split]
deschalcud$variable[deschalcud$variable == "Descriptionchallenge"] <- "DescriptionchallengeCuddlers"### Add brand name to question name [after split]

### Diaper - Faced Challenge - Retailer Brand ###
deschalretb <- deschal_dai[deschal_dai$PenetrationMostP3M == "Retailer Brand",] ### Subset Retailer Brand Only
deschalretb$variable[deschalretb$variable == "BSPDescriptionchallenge"] <- "BSPDescriptionchallengeRetailerBrand"### Add brand name to question name [before split]
deschalretb$variable[deschalretb$variable == "Descriptionchallenge"] <- "DescriptionchallengeRetailerBrand"### Add brand name to question name [after split]

### Diaper - Faced Challenge - Other ###
deschalother <- deschal_dai[deschal_dai$PenetrationMostP3M == "Other",] ### Subset Other Only
deschalother$variable[deschalother$variable == "BSPDescriptionchallenge"] <- "BSPDescriptionchallengeOther"### Add brand name to question name [before split]
deschalother$variable[deschalother$variable == "Descriptionchallenge"] <- "DescriptionchallengeOther"### Add brand name to question name [after split]

deschal_daifin <- bind_rows(deschalpam,deschalhug,deschalcud,deschalretb,deschalother)

deschal_daifin <- subset(deschal_daifin,!deschal_daifin$value %in% c("NA",NA,""))


### Combine main data with the split one
dt3 <- bind_rows(dt3,deschal_daifin)

dt3$PenetrationMostP3M <- NULL ### Drop PenetrationMostP3M variable


dt2 <- select(dt2,-contains("challenges."))


# Creating created Date variable -----------------------------------------------


dt3$Monthcoded <- dt3$month

dt3 <- dt3 %>% mutate(Monthcoded = recode(Monthcoded,"January"="01","February"="02","March"="03","April"="04","May"="05","June"="06","July"="07","August"="08","September"="09","October"="10","November"="11","December"="12"))

dt3$CreatedDate <- paste0(dt3$year,"-",dt3$Monthcoded,"-","01")

# dt3$CreatedDate <- as.Date(dt3$CreatedDate)

# col_order <- c("surveyid","CreatedDate",colnames(select(dt3,-c("CreatedDate","surveyid"))))
# 
# dt4 <- dt3[,col_order]
# 
# dt4$Monthcoded <- NULL ### Drop Monthcoded

dt4 <- dt3
# Column transformation --------------------------------------------------------

colnames(dt4) <- colnames(dt4) %>% str_to_title()

colnames(dt4) <- colnames(dt4) %>% str_replace_all(c("Month\\_year"="Month_Year",
                                                     "Surveyid"="SurveyId","Createddate"="CreatedDate"))



##### Diaper---Ordering------------------------

unique(dt4$Variable) %>% write.csv("column_names.csv")

### Province

prov_list <- unique(dt4$Variable)[str_detect(unique(dt4$Variable),"(province)")]

dt4$Value[dt4$Variable %in% prov_list] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

dt4$Value[dt4$Variable %in% prov_list] = str_replace_all(
  dt4$Value[dt4$Variable %in% prov_list],"(Gauteng)","A. Gauteng")

dt4$Value[dt4$Variable %in% prov_list] = str_replace_all(
  dt4$Value[dt4$Variable %in% prov_list],"(KwaZulu-Natal)","B. KwaZulu-Natal")

dt4$Value[dt4$Variable %in% prov_list] = str_replace_all(
  dt4$Value[dt4$Variable %in% prov_list],"(Limpopo)","C. Limpopo")

dt4$Value[dt4$Variable %in% prov_list] = str_replace_all(
  dt4$Value[dt4$Variable %in% prov_list],"(Western Cape)","D. Western Cape")

dt4$Value[dt4$Variable %in% prov_list] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()


### Race

race_list <- unique(dt4$Variable)[str_detect(unique(dt4$Variable),"(race)")]

dt4$Value[dt4$Variable %in% race_list] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

dt4$Value[dt4$Variable %in% race_list] = str_replace_all(
  dt4$Value[dt4$Variable %in% race_list],"(Black)","A. Black")

dt4$Value[dt4$Variable %in% race_list] = str_replace_all(
  dt4$Value[dt4$Variable %in% race_list],"(White)","B. White")

dt4$Value[dt4$Variable %in% race_list] = str_replace_all(
  dt4$Value[dt4$Variable %in% race_list],"(Coloured)","C. Coloured")

dt4$Value[dt4$Variable %in% race_list] = str_replace_all(
  dt4$Value[dt4$Variable %in% race_list],"(Indian)","D. Indian")

dt4$Value[dt4$Variable %in% race_list] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()


### Age_group

age_list <- unique(dt4$Variable)[str_detect(unique(dt4$Variable),"(age.group)|(Age.Group)|(Age Group)")]

dt4$Value[dt4$Variable %in% age_list] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

dt4$Value[dt4$Variable %in% age_list] = str_replace_all(
  dt4$Value[dt4$Variable %in% age_list],"(15-24)","A. 15-24")

dt4$Value[dt4$Variable %in% age_list] = str_replace_all(
  dt4$Value[dt4$Variable %in% age_list],"(25-34)","B. 25-34")

dt4$Value[dt4$Variable %in% age_list] = str_replace_all(
  dt4$Value[dt4$Variable %in% age_list],"(35-49)","C. 35-49")

dt4$Value[dt4$Variable %in% age_list] = str_replace_all(
  dt4$Value[dt4$Variable %in% age_list],"(50\\+)","D. 50+")

dt4$Value[dt4$Variable %in% age_list] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()


###  Household Income

householdinc_list <- unique(dt4$Variable)[str_detect(unique(dt4$Variable),"(household.income)|(Household.Income)|(Household Income)")]

dt4$Value[dt4$Variable %in% householdinc_list] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

dt4$Value[dt4$Variable %in% householdinc_list] = str_replace_all(
  dt4$Value[dt4$Variable %in% householdinc_list],"(1-4999)","A. 1-4999")

dt4$Value[dt4$Variable %in% householdinc_list] = str_replace_all(
  dt4$Value[dt4$Variable %in% householdinc_list],"(5000-19999)","B. 5000-19999")

dt4$Value[dt4$Variable %in% householdinc_list] = str_replace_all(
  dt4$Value[dt4$Variable %in% householdinc_list],"(20000 and above)","C. 20000 and above")

dt4$Value[dt4$Variable %in% householdinc_list] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()


###Pampers Sub-brands

pamptype_list <- sort(unique(dt4$Variable)[str_detect(unique(dt4$Variable),"(PampersSubbrands)|(ConsiderationPampers)|(penetrationpamperssubbrandsmostp3m)")])

dt4$Value[dt4$Variable %in% pamptype_list] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

dt4$Value[dt4$Variable %in% c(pamptype_list)] = stringr :: str_replace_all(
  dt4$Value[dt4$Variable %in% c(pamptype_list)],"(pampers aloe nappies ultra nappie)|(Pampers aloe nappies / Ultra Skin Comfort Nappies)","A. Pampers aloe nappies / Ultra Skin Comfort Nappies")

dt4$Value[dt4$Variable %in% c(pamptype_list)] = stringr :: str_replace_all(
  dt4$Value[dt4$Variable %in% c(pamptype_list)],"(pampers aloe pullups ultra pants)|(Pampers Aloe Pullups/ Pampers ultra skin comfort pants)|(pampers ultra skin comfort pants)|(pampers ultra skin comfortaloe n)","B. Pampers Aloe Pullups/ Pampers ultra skin comfort pants")

dt4$Value[dt4$Variable %in% c(pamptype_list)] = stringr :: str_replace_all(
  dt4$Value[dt4$Variable %in% c(pamptype_list)],"(pampers premium care nappies)|(Pampers Active Baby dry)|(pampers active baby dry)|(pampers baby dry nappies)|(pampers new baby dry)|(Pampers New baby Dry)","C. Pampers premium care nappies")

dt4$Value[dt4$Variable %in% c(pamptype_list)] = stringr :: str_replace_all(
  dt4$Value[dt4$Variable %in% c(pamptype_list)],"(C. D. Pampers premium care Pants nappies)","C. Pampers premium care nappies")

dt4$Value[dt4$Variable %in% c(pamptype_list)] = stringr :: str_replace_all(
  dt4$Value[dt4$Variable %in% c(pamptype_list)],"(pampers premium care pants)|(Pampers premium care)|(pampers premium care)|
(pampers pants)|(Pampers pants)|(pampers pants)","D. Pampers premium care Pants")


dt4$Value[dt4$Variable %in% c(pamptype_list)] = stringr :: str_replace_all(
  dt4$Value[dt4$Variable %in% c(pamptype_list)],"(none of the above)|(none)","E. None of the above")


dt4$Value[dt4$Variable %in% c(pamptype_list)] = stringr :: str_replace_all(
  dt4$Value[dt4$Variable %in% c(pamptype_list)],"(C. D. Pampers premium care Pants nappies)","C. Pampers premium care nappies")

dt4$Value[dt4$Variable %in% c(pamptype_list)] = stringr :: str_replace_all(
  dt4$Value[dt4$Variable %in% c(pamptype_list)],"(^NA$)","")

###Checking if all cases have replaced

dt4$Value[dt4$Variable %in% pamptype_list] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()


### MainBrands List - Diaper --- Ordering
list_brand_dia <- sort(unique(dt4$Variable)[str_detect(unique(dt4$Variable),"(BrandAwareness.TOM)|(BrandADAwareness.TOM)|(AidedBrandAwareness)|(AidedBrandADAwareness)|(TotalSpontaneousBrandAwareness)|(TotalSpontaneousBrandADAwareness)|(^PenetrationP7D$)|(^PenetrationP4W$)|(^PenetrationP3M$)|(^penetrationmostp3m$)|(^Consideration$)|(^Considerationset$)|(^EquityScores$)|(equityattributes)|(diaperbrandinadvert)|(pampersbrandinadvert3)|(ValuePerception1)|(PantsIncidenceBrands)")])

dt4$Value[dt4$Variable %in% list_brand_dia] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

dt4$Value[dt4$Variable %in% c(list_brand_dia)] = stringr :: str_replace_all(
  dt4$Value[dt4$Variable %in% c(list_brand_dia)],"( Pampers)|( pampers)|(Pampers)|(Pampers)|(pampers)","A. Pampers")

dt4$Value[dt4$Variable %in% c(list_brand_dia)] = stringr :: str_replace_all(
  dt4$Value[dt4$Variable %in% c(list_brand_dia)],"( Cuddlers)|( cuddlers)|(Cuddlers)|(cuddlers)","B. Cuddlers")


dt4$Value[dt4$Variable %in% c(list_brand_dia)] = stringr :: str_replace_all(
  dt4$Value[dt4$Variable %in% c(list_brand_dia)],"( Huggies)|( huggies)|(Huggies)|(huggies)|(Buggie)|(Haggis)","C. Huggies")

dt4$Value[dt4$Variable %in% c(list_brand_dia)] = stringr :: str_replace_all(
  dt4$Value[dt4$Variable %in% c(list_brand_dia)],"(Lovies)|(lovies)","D. Lovies")


dt4$Value[dt4$Variable %in% c(list_brand_dia)] = stringr :: str_replace_all(
  dt4$Value[dt4$Variable %in% c(list_brand_dia)],"(Clicks made 4 baby)|(clicks made for baby)|(Clicks made 4 baby)|(Clicks)|(clicks)","E. Clicks made 4 baby")

dt4$Value[dt4$Variable %in% c(list_brand_dia)] = stringr :: str_replace_all(
  dt4$Value[dt4$Variable %in% c(list_brand_dia)],"(dischembabythings)|(Dischem Baby Things)|(dischem)","F. Dischem Baby Things")

dt4$Value[dt4$Variable %in% c(list_brand_dia)] = stringr :: str_replace_all(
  dt4$Value[dt4$Variable %in% c(list_brand_dia)],"( retailerbrand)|(Retailer Brand)|(retailer brand)|(retailerbrand)|(Retail Brand)|(retail brand)","G. Retailer Brand")

dt4$Value[dt4$Variable %in% c(list_brand_dia)] = stringr :: str_replace_all(
  dt4$Value[dt4$Variable %in% c(list_brand_dia)],regex("(abc)|(absorbers)|(active)|(Baby Care)|(Baby Elephant)|(baby master)|(Baby Master)|(Baby Panda)|(babyjoy)|(baby steps)|(bamboo baby)|(Babysoft)|(babysoft)|( bamboo baby)|(bambo nature)|(bamboo eco nappies)|(Bambo Nature)|(bamboo)|(bambo)|(Bimbo)|(cherubs)|(Comfort)|( comfort)|(Comfy)|(Cuddlesome)|(cuddlesome)|( cuddlesome)|(Cuddlez)|(cuddles)|(Cuddles)|( cuddles)|(cuties)|(dryfirst)|(drynfree)|(Dry Love)|(Drylove)|(DryLove)|( drylove)|(drylove)|(Drynaps)|(DryNaps)|(Drypers)|( drypers)|(Easy to wear)|(Happy)|(HeyBaby)|(hi baby)|(homebrand)|(jetcares)|(Johnson's baby)|(Johnson's Baby)|(Johnsons)|(Johnson's)|(Kiddies)|(Kimbies)|(kimbies)|( kimbies)|(Kisskids)|(Lil Masters)|( little masters)|(Luvs)|(mybaby)|(my kidz)|(makleen)|(Newborns)|(Nestle)|(nipnap)|(Panda)|( panda)|(panda)|(Perfect )|(Pull-Ups)|(Premier)|(premium care)|(Premium)|( premium)|( ritefit)|(Royal)|(sainsbury)|(Sleep and play)|(Sunfree)|(SunFree)|(sweet baby)|(tiny tots)|(tinytots)|(toto)|(Open)|(Other)|(other)|(myearth)|(made 4 baby)|(softcare)", ignore_case = TRUE),"H. Other")



dt4$Value[dt4$Variable %in% c(list_brand_dia)] = stringr :: str_replace_all(
  dt4$Value[dt4$Variable %in% c(list_brand_dia)],"(E. Clicks H. Other)","E. Clicks made 4 baby")

dt4$Value[dt4$Variable %in% c(list_brand_dia)] = stringr :: str_replace_all(
  dt4$Value[dt4$Variable %in% c(list_brand_dia)],"(None)|(N/A)|(none)","I. None")


dt4$Value[dt4$Variable %in% c(list_brand_dia)] = stringr :: str_replace_all(
  dt4$Value[dt4$Variable %in% c(list_brand_dia)],"(Don't know)|(Don't Know)|(998)|(Can't remember)|(Can't recall)|(don'tknow)","J. Don't know")

dt4$Value[dt4$Variable %in% c(list_brand_dia)] = stringr :: str_replace_all(
  dt4$Value[dt4$Variable %in% c(list_brand_dia)],"(Invalid)|(Invalid response)","K. Invalid response")


dt4$Value[dt4$Variable %in% c(list_brand_dia)] = stringr :: str_replace_all(
  dt4$Value[dt4$Variable %in% c(list_brand_dia)],"(NA)","")

###Checking if all cases have replaced

dt4$Value[dt4$Variable %in% list_brand_dia] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()


# Diaper AD Copy & Yes/No questions --------------------------------------------  

list_yesno_dia <- sort(unique(dt4$Variable)[str_detect(unique(dt4$Variable),"(seendiaperadverton.tv)|(facedchallenge)|(firsttimepurchases)|(^numberofchildren$)|(noticeinpast3months)|(packshot1)|(packshot2)|(packshot1tried)|(packshot2tried)|(unaidedbrandawarenesstomlineupsyesno)|(tvviewership)|(pamperskolad)|(everusedpants)")])

dt4$Value[dt4$Variable %in% c(list_yesno_dia)] = stringr :: str_replace_all(
  dt4$Value[dt4$Variable %in% c(list_yesno_dia)],"(Yes)|(yes)","A. Yes")


dt4$Value[dt4$Variable %in% c(list_yesno_dia)] = stringr :: str_replace_all(
  dt4$Value[dt4$Variable %in% c(list_yesno_dia)],"(No)|(no)","B. No")

###Checking if all cases have replaced

dt4$Value[dt4$Variable %in% list_yesno_dia] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()


### Purchase Intent ||| ### DiaperClaims

purch_intentdclaim <- unique(dt4$Variable)[str_detect(unique(dt4$Variable),"(purchaseintent)|(diaperclaims)")]

dt4$Value[dt4$Variable %in% purch_intentdclaim] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

dt4$Value[dt4$Variable %in% purch_intentdclaim] = str_replace_all(
  dt4$Value[dt4$Variable %in% purch_intentdclaim],"(Definitely would buy)","A. Definitely would buy")

dt4$Value[dt4$Variable %in% purch_intentdclaim] = str_replace_all(
  dt4$Value[dt4$Variable %in% purch_intentdclaim],"(Probably would buy)","B. Probably would buy")

dt4$Value[dt4$Variable %in% purch_intentdclaim] = str_replace_all(
  dt4$Value[dt4$Variable %in% purch_intentdclaim],"(Might or might not buy)","C. Might or might not buy")

dt4$Value[dt4$Variable %in% purch_intentdclaim] = str_replace_all(
  dt4$Value[dt4$Variable %in% purch_intentdclaim],"(Probably would not buy)","D. Probably would not buy")

dt4$Value[dt4$Variable %in% purch_intentdclaim] = str_replace_all(
  dt4$Value[dt4$Variable %in% purch_intentdclaim],"(Definitely would not buy)","E. Definitely would not buy")

# dt4$Value[dt4$Variable %in% purch_intentdclaim] = str_replace_all(
#   dt4$Value[dt4$Variable %in% purch_intentdclaim],"(Yes)","A. Yes")
# 
# dt4$Value[dt4$Variable %in% purch_intentdclaim] = str_replace_all(
#   dt4$Value[dt4$Variable %in% purch_intentdclaim],"(No)","B. No")

### Checking if replacement worked
dt4$Value[dt4$Variable %in% purch_intentdclaim] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()


### Youngest Child Age

youngchage_list <- unique(dt4$Variable)[str_detect(unique(dt4$Variable),"(youngestchildage)")]

dt4$Value[dt4$Variable %in% youngchage_list] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

dt4$Value[dt4$Variable %in% youngchage_list] = str_replace_all(
  dt4$Value[dt4$Variable %in% youngchage_list],"(0-3 months)","A. 0-3 months")

dt4$Value[dt4$Variable %in% youngchage_list] = str_replace_all(
  dt4$Value[dt4$Variable %in% youngchage_list],"(3-6 months)","B. 3-6 months")

dt4$Value[dt4$Variable %in% youngchage_list] = str_replace_all(
  dt4$Value[dt4$Variable %in% youngchage_list],"(6 months to 1 year)","C. 6 months to 1 year")

dt4$Value[dt4$Variable %in% youngchage_list] = str_replace_all(
  dt4$Value[dt4$Variable %in% youngchage_list],"(1-2 years)","D. 1-2 years")

dt4$Value[dt4$Variable %in% youngchage_list] = str_replace_all(
  dt4$Value[dt4$Variable %in% youngchage_list],"(2-3 years)","E. 2-3 years")

### Checking if replacement worked
dt4$Value[dt4$Variable %in% youngchage_list] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()



### Size of disposable diaper

size_disposdialist <- unique(dt4$Variable)[str_detect(unique(dt4$Variable),"(sizediaper)")]

dt4$Value[dt4$Variable %in% size_disposdialist] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

dt4$Value[dt4$Variable %in% size_disposdialist] = str_replace_all(
  dt4$Value[dt4$Variable %in% size_disposdialist],"(Size 0)","A. Size 0")

dt4$Value[dt4$Variable %in% size_disposdialist] = str_replace_all(
  dt4$Value[dt4$Variable %in% size_disposdialist],"(Size 1)","B. Size 1")

dt4$Value[dt4$Variable %in% size_disposdialist] = str_replace_all(
  dt4$Value[dt4$Variable %in% size_disposdialist],"(Size 2)","C. Size 2")

dt4$Value[dt4$Variable %in% size_disposdialist] = str_replace_all(
  dt4$Value[dt4$Variable %in% size_disposdialist],"(Size 3\\/3\\+)","D. Size 3/3+")

dt4$Value[dt4$Variable %in% size_disposdialist] = str_replace_all(
  dt4$Value[dt4$Variable %in% size_disposdialist],"(Size 4\\/4\\+)","E. Size 4/4+")

dt4$Value[dt4$Variable %in% size_disposdialist] = str_replace_all(
  dt4$Value[dt4$Variable %in% size_disposdialist],"(Size 5\\/5\\+)","F. Size 5/5+")

dt4$Value[dt4$Variable %in% size_disposdialist] = str_replace_all(
  dt4$Value[dt4$Variable %in% size_disposdialist],"(Size 6)","G. Size 6")

### Checking if replacement worked
dt4$Value[dt4$Variable %in% size_disposdialist] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()


### MessageRecallHuggies

satavar <- unique(dt4$Variable)[str_detect(unique(dt4$Variable),"(MessageRecall4Huggies)")]

dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(gold has launched new and improved nappie)","A. Huggies gold has launched new and improved nappies")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(gold lasts through the night)","B. Huggies Gold lasts through the night")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(gold has cloud soft layers)","C. Huggies Gold has cloud soft layers")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(gold has shea butter)","D. Huggies gold has Shea butter")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(gold has organic material)","E. Huggies Gold has organic material")


dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(^NA$)","")

### Checking if replacement worked
dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()


### MessageRecall1Pampers

# fff <- dt2
# dt2 <- fff

# satavar <- unique(dt4$Variable)[str_detect(unique(dt4$Variable),"(^MessageRecallPampers[5-8]$)")]

satavar <- unique(dt4$Variable)[str_detect(unique(dt4$Variable),"(MessageRecall1Pampers)")]

dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(premium care is soft)","A. Pampers premium care is soft")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(premium care absorbs the pee quickly)","B. Pampers premium care absorbs the pee quickly")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(premium care allows babys skin to breathe)","C. Pampers premium care allows baby's skin to breathe")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(premium care is for newborn babies)","D. Pampers premium care is for newborn babies")


dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(NA)","")

### Checking if replacement worked
dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

#### MessageRecall2Pampers

satavar <- unique(dt4$Variable)[str_detect(unique(dt4$Variable),"(MessageRecall2Pampers)")]

dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(premium care is soft as cotton)","A. Pampers premium care is soft as cotton")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(premium care offers ultra skin comfort to)","B. Pampers premium care offers ultra skin comfort to babies")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(premium care allows babys skin breathe)","C. Pampers premium care allows baby's skin breathe")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(premium care is for newborn babies)","D. Pampers premium care is for newborn babies")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(premium care has unique airflow channels)","E. Pampers premium care has unique airflow channels")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(premium care is made from organic materia)","F. Pampers premium care is made from organic material")


dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(NA)","")

### Checking if replacement worked
dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

### MessageRecall3Pampers

satavar <- unique(dt4$Variable)[str_detect(unique(dt4$Variable),"(MessageRecall3Pampers)")]

dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(pants protects babys skin from rashes)","A. Pampers Pants protects baby's skin from rashes")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(pants are for active babies)","B. Pameprs pants are for active babies")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(pants lasts through the night)","C. Pampers pants lasts through the night")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(pants are easy to put on and take off)","D. Pampers pants are easy to put on and take off")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(pants gives upto 0 leaks)","E. Pampers pants gives upto 0% leaks")


dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(NA)","")

### Checking if replacement worked
dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

### ContentPlatforms

satavar <- unique(dt4$Variable)[str_detect(unique(dt4$Variable),"(ContentPlatforms)")]

dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(tiktok)","A. Tiktok")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(instagram)","B. Instagram")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(facebook)","C. Facebook")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(youtube)","D. Youtube")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(^tv$)|(tv)","E. TV")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(dstv)","F. DSTV")


dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(dsE. TV)","F. DSTV")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(smart tv)","G. Smart TV [Netflix / OTT / Prime / etc]")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(smart E. TV)","G. Smart TV [Netflix / OTT / Prime / etc]")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(other specify)","H. Other [specify]")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(None)|(none)","I. None")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(Invalid)|(invalid)","J. None")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(Snapchat)|(snapchat)","K. Snapchat")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(At the store)","L. At the store")

### Checking if replacement worked
dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()


### dailycount

satavar <- unique(dt4$Variable)[str_detect(unique(dt4$Variable),"(dailycount)")]

dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(1)","A. 1")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(2)","B. 2")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(3)","C. 3")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(4)","D. 4")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(5)","E. 5")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(6\\+)","E. 6+")
### Checking if replacement worked
dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()


### PenetrationPampersMostP4W

satavar <- unique(dt4$Variable)[str_detect(unique(dt4$Variable),"penetrationpampersmostp4w")]

dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(Pampers aloe nappies / Ultra Skin Comfort Nappies)|(Pampers aloe nappies / ultra skin comfort nappies)|(Pampers Ultra Skin Comfort/Aloe Nappies)","A. Pampers aloe nappies / Ultra Skin Comfort Nappies")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(Pampers Aloe Pullups/ Pampers ultra skin comfort pants)|
  (Pampers aloe pullups/ ultra skin comfort pants)|(Pampers Ultra skin comfort pants)|(Pampers aloe pullups/ ultra skin comfort pants)","B. Pampers Aloe Pullups/ Pampers ultra skin comfort pants")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(Pampers Baby dry  nappies)","C. Pampers Baby dry  nappies")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(Pampers pants)","D. Pampers pants")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(Pampers premium care nappies)","E. Pampers premium care nappies")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(Pampers premium care Pants)","F. Pampers premium care Pants")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(None)","G. None")


### Checking if replacement worked
dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()


### Store

satavar <- unique(dt4$Variable)[str_detect(unique(dt4$Variable),"(Store)")]

dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(clicks)","A. Clicks")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(dischem)","B. Dischem")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(^checkers$)|(checkers)","C. Checkers")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(shoprite)","D. Shoprite")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(woolies)","E. Woolies")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(spar)","F. Spar")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(pnp)","G. PnP")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(gamemakro)","H. Game/Makro")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(boxers)","I. Boxers")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(spaza)","J. Spaza stores")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(cash n carry)","K. Cash n Carry stores")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(checkers 6060)","L. Checkers 6060")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(takealot)","M. TakeAlot")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(amazon)","N. Amazon")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(online shopping)","O. Online shopping - Woolies dash / PnP ASAP / Dischem delivered / Clicks online / Spar2U")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(other)","P. Other")

### Checking if replacement worked
dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()


### UseOfEachPlatform

satavar <- unique(dt4$Variable)[str_detect(unique(dt4$Variable),"(UseOfEachPlatform)")]

dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(entertainment videos)","A. Entertainment videos")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(learn something neweducation)","B. Learn something new/Education")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(catch up with friends)","C. Catch up with friends")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(for my research)","D. For my research")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(look for product reviews)","E. Look for product reviews")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(watch life style videos)","F. Watch life style videos")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(news)","G. News")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(moms groups for suggestions)","H. Moms groups for suggestions")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(watch influencer videos)","I. Watch influencer videos")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(other specify)","J. Other [specify]")

### Checking if replacement worked
dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()


### childrenunder3

satavar <- unique(dt4$Variable)[str_detect(unique(dt4$Variable),"(numchildren)|(childrenunder3)")]

dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(1)","A. 1")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(2)","B. 2")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(^3$)","C. 3")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(3+)","D. 3+")


### Checking if replacement worked
dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()


### PantsDriver

satavar <- unique(dt4$Variable)[str_detect(unique(dt4$Variable),"(PantsDriver)")]

dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(i am using pants for potty training)","A. I am using Pants for potty training")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(pants is a better fit than taped for my baby)","B. Pants is a better fit than taped for my baby")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(pants has lesserno leaks vs taped)","C. Pants has lesser/no leaks vs taped")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(pants helps my baby move freelycomfortably)","D. Pants helps my baby move freely/comfortably")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(pants protects from overnight rashes and leaks)","E. Pants protects from overnight rashes and leaks")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(its easy to put on)","F. It's easy to put on")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(its easy to take off and dispose)","G. It's easy to take off and dispose")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(pants fit is better for my active baby)","H. Pants fit is better for my active baby")

### Checking if replacement worked
dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()


### PantsBarriers

satavar <- unique(dt4$Variable)[str_detect(unique(dt4$Variable),"(PantsBarriers)")]

dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(i dont know what is different between pants and re)","A. I dont know what is different between pants and regular diaper")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(it is only for potty training)","B. It is only for potty training")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(i dont like using pants in winters because its dif)","C. I dont like using pants in winters because it’s difficult to change the baby")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(i dont know how to use it)","D. I dont know how to use it")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(i dont know how to take it off)","E. I dont know how to take it off")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(its not value for my money)","F. Its not value for my money")

### Checking if replacement worked
dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()


### PantsLoyalty

satavar <- unique(dt4$Variable)[str_detect(unique(dt4$Variable),"(PantsLoyalty)")]

dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(pampers aloe pullups ultra skin comfort pants)","A. Pampers aloe pullups/ ultra skin comfort pants")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(pampers premium care pants)","B. Pampers premium care Pants")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(huggies dry comfort pants)","C. Huggies Dry comfort Pants")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(huggies gold pants)","D. Huggies Gold pants")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(lovies premium pants)","E. Lovies premium pants")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(clicks pull ups)","F. Clicks Pull ups")

### Checking if replacement worked
dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()


### PriceperceptionPC

satavar <- unique(dt4$Variable)[str_detect(unique(dt4$Variable),"(priceperceptionpc)")]

dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(I will not pay more)","A. I will not pay more")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(Less than 20 ZAR)","B. Less than 20 ZAR")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(20-30 ZAR)","C. 20-30 ZAR")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(30-40 ZAR)","D. 30-40 ZAR")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(40-60 ZAR)","E. 40-60 ZAR")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(60\\+ ZAR)","F. 60+ ZAR")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(I will not buy it)","F. I will not buy it")

### Checking if replacement worked
dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()


### pantsusage

satavar <- unique(dt4$Variable)[str_detect(unique(dt4$Variable),"(pantsusage)")]

dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(I sometimes use pull ups and sometimes taped nappies)","A. I sometimes use pull ups and sometimes taped nappies")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(I exclusively use pull ups the entire time)","B. I exclusively use pull ups the entire time")

### Checking if replacement worked
dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()


### pantsadoption

satavar <- unique(dt4$Variable)[str_detect(unique(dt4$Variable),"(pantsadoption)")]

dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(Only one more time and then stopped)","A. Only one more time and then stopped")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(Only two more times and then stopped)","B. Only two more times and then stopped")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(Only three more times and then stopped)","C. Only three more times and then stopped")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(More than three more times and then stopped)","D. More than three more times and then stopped")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(I always continued to buy pants after 1st trial to date)","E. I always continued to buy pants after 1st trial to date")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(Never purchased again after 1st trial)","F. Never purchased again after 1st trial")

### Checking if replacement worked
dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()


### pantsadoption

satavar <- unique(dt4$Variable)[str_detect(unique(dt4$Variable),"(vfmforpc)|(vfmforpants)")]

dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(1=Poor value for money)","A. 1=Poor value for money")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(2=2)","B. 2=2")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(3=3)","C. 3=3")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(4=4)","D. 4=4")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(5=Good value for money)","E. 5=Good value for money")

dt4$Value[dt4$Variable %in% satavar] = str_replace_all(
  dt4$Value[dt4$Variable %in% satavar],"(6=Not aware of this brand)","F. 6=Not aware of this brand")

### Checking if replacement worked
dt4$Value[dt4$Variable %in% satavar] %>% str_split("\\|") %>% unlist()%>% sort() %>% unique()

# Adding Counts ----------------------------------------------------------------

dt5 <- dt4 %>% group_by(Country,Month,Month_Year,CreatedDate,Variable,Value)%>% dplyr::summarize(n=n())


dt5 <- dplyr::rename(dt5,"Count" = "n") ### rename the new column

### convert NA to blank
dt5$Value[dt5$Value == "NA"] <- ""

dt6 <- dt5[!dt5$Value %in% c("",NA,"NA","TRUE"),] ### Drop un-necessary answers

dt6 <- data.frame(dt6)

dt7 <- dt6 %>% group_by(CreatedDate,Variable) %>% dplyr::mutate(Total = sum(Count))


# SATA questions Paste BSP total counts to actual variable and drop them -------

### BSP stands for before splitting

dt7 <- data.frame(dt7)

beforesplit_list <- c("BSPTotalSpontaneousBrandAwareness","BSPTotalSpontaneousBrandADAwareness","BSPAidedBrandAwareness","BSPAidedBrandADAwareness","BSPPenetrationP4W","BSPPenetrationP3M","BSPConsideration","BSPConsiderationset","BSPAwarenessCuddlersSubbrands","BSPAwarenessHuggiesSubbrands","BSPAwarenessPampersSubbrands","BSPAwarenessRetailSubbrands","BSPPenetrationCuddlersSubbrandsP4W","BSPPenetrationHuggiesSubbrandsP4W","BSPPenetrationPampersSubbrandsP4W","BSPPenetrationRetailSubbrandsP4W", "BSPPenetrationCuddlersSubbrandsP3M","BSPPenetrationHuggiesSubbrandsP3M","BSPPenetrationPampersSubbrandsP3M","BSPPenetrationRetailSubbrandsP3M","BSPConsiderationCuddlers","BSPConsiderationHuggies","BSPConsiderationPampers","BSPConsiderationRetailbrands","BSPPenetrationP7D", "BSPPenetrationCuddlersSubbrandsP7D","BSPPenetrationHuggiesSubbrandsP7D", "BSPPenetrationPampersSubbrandsP7D", "BSPPenetrationRetailSubbrandsP7D","BSPDescriptionchallenge","DescriptionchallengePampers","BSPDescriptionchallengeHuggies","BSPDescriptionchallengeCuddlers","BSPDescriptionchallengeRetailerBrand","BSPDescriptionchallengeOther","BSPAidedBrandAwareness","BSPAidedBrandAwareness","BSPAidedBrandAwareness","BSPAidedBrandAwareness","BSPAidedBrandAwareness","BSPAidedBrandAwareness","BSPAidedBrandAwareness","BSPAidedBrandAwareness","BSPAidedBrandAwareness","BSPAidedBrandAwareness","BSPMessageRecallHuggies","BSPMessageRecallHuggies2", "BSPMessageRecallHuggies3","BSPMessageRecallHuggies4","BSPMessageRecallPampers","BSPMessageRecallPampers2", "BSPMessageRecallPampers3", "BSPMessageRecallPampers4","BSPMessageRecallPampers5","BSPMessageRecallLovies6","BSPBrandsAwareOfChange", "BSPChangesObserved1", "BSPChangesObserved2", "BSPChangesObserved3","BSPChangesObserved4", "BSPChangesObserved5", "BSPChangesObserved6","BSPChangesObserved7", "BSPChangesObserved8", "BSPChangesObserved9","BSPChangesObserved10", "BSPChangesObserved11", "BSPChangesObserved12", "BSPChangesObserved13", "BSPChangesObserved14","BSPChangesObserved15", "BSPChangesObserved16","BSPChangesObserved17","BSPChangesObserved18", "BSPChangesObserved19","BSPNotTriedProduct", "BSPBrandClaims","BSPTotalSpontaneousLineUpsBrandAwareness","IdealNappyOE","BSPWipeUseFrequency","BSPWipesBrandAwareness", "BSPWipesBrandPurchase", "BSPWipesBrandPurchaseP3M","BSPWipesSubBrandPurchaseP3MPampers","BSPWipesSubBrandPurchaseP3MJJ","BSPWipesSubBrandPurchaseP3MHuggies","BSPWipesSubBrandPurchaseP3MClicks","BSPWipesSubBrandPurchaseP3MCuddlers","BSPWipesSubBrandPurchaseP3MPigeon", "BSPWipesSubBrandPurchaseP3MCherubs","BSPValuePerception1","BSPIdealPremiumNappy","BSPBiggestConcerns","BSPContentPlatforms","BSPCampaignAbout","BSPCampaignMessage","BSPPampersSubbrandHours","BSPHuggiesSubbrandHours","BSPQ069INVTYPE","BSPQ071INVAWAREPROD","BSPQ072INVTRIALPROD","BSPQ073INVSOAPRODNappies","BSPQ074INVBENEFITPROD","BSPQ075INVTRIALDRIVERSNappies","BSPQ076INVTRIALBARRIERNappies","BSPQ073INVSOAPRODPants","BSPQ075INVBENEFITPROD","BSPQ075INVTRIALDRIVERSPants","BSPQ076INVTRIALBARRIERPants","BSPAwarenessLoviesSubbrands","BSPAwarenessClicksSubbrands","BSPStore","BSPUseOfEachPlatformTiktok","BSPUseOfEachPlatformInstagram","BSPUseOfEachPlatformFacebook","BSPUseOfEachPlatformYouTube","BSPUseOfEachPlatformDSTV","BSPUseOfEachPlatformSmartTV","BSPUseOfEachPlatformOther","BSPPenetrationClicksSubbrandsP4W","BSPPenetrationLoviesSubbrandsP4W","BSPDiaperUsePampers","BSPDiaperUseHuggies","BSPDiaperUseLovies","BSPDiaperUseClicks","BSPPooLeakageBrand","BSPPooLeakagePampers","BSPPooLeakageHuggies","BSPPooLeakageClicks","BSPPooLeakageLovies","BSPPantsDriver","BSPPantsLoyalty","BSPPantsBarriers","BSPMessageRecall1Pampers","BSPMessageRecall2Pampers","BSPMessageRecall3Pampers","BSPMessageRecall4Huggies","BSPValuePerceptionFeatures","BSPValuePerceptionNEW","BSPPampersPremiumRecall","BSPPantsIncidenceBrands","BSPPampersKOLrecall")


aftersplit_list <- c("TotalSpontaneousBrandAwareness","TotalSpontaneousBrandADAwareness","AidedBrandAwareness","AidedBrandADAwareness","PenetrationP4W","PenetrationP3M","Consideration","Considerationset","AwarenessCuddlersSubbrands","AwarenessHuggiesSubbrands","AwarenessPampersSubbrands", "AwarenessRetailSubbrands","PenetrationCuddlersSubbrandsP4W","PenetrationHuggiesSubbrandsP4W","PenetrationPampersSubbrandsP4W","PenetrationRetailSubbrandsP4W","PenetrationCuddlersSubbrandsP3M","PenetrationHuggiesSubbrandsP3M","PenetrationPampersSubbrandsP3M","PenetrationRetailSubbrandsP3M","ConsiderationCuddlers","ConsiderationHuggies","ConsiderationPampers","ConsiderationRetailbrands","PenetrationP7D", "PenetrationCuddlersSubbrandsP7D","PenetrationHuggiesSubbrandsP7D", "PenetrationPampersSubbrandsP7D", "PenetrationRetailSubbrandsP7D","Descriptionchallenge","DescriptionchallengePampers","DescriptionchallengeHuggies","DescriptionchallengeCuddlers","DescriptionchallengeRetailerBrand","DescriptionchallengeOther","AidedBrandAwareness","AidedBrandAwareness","AidedBrandAwareness","AidedBrandAwareness","AidedBrandAwareness","AidedBrandAwareness","AidedBrandAwareness","AidedBrandAwareness","AidedBrandAwareness","AidedBrandAwareness","MessageRecallHuggies","MessageRecallHuggies2","MessageRecallHuggies3","MessageRecallHuggies4", "MessageRecallPampers","MessageRecallPampers2", "MessageRecallPampers3","MessageRecallPampers4","MessageRecallPampers5","MessageRecallLovies6","BrandsAwareOfChange", "ChangesObserved1", "ChangesObserved2","ChangesObserved3", "ChangesObserved4", "ChangesObserved5", "ChangesObserved6","ChangesObserved7", "ChangesObserved8","ChangesObserved9", "ChangesObserved10", "ChangesObserved11", "ChangesObserved12", "ChangesObserved13", "ChangesObserved14","ChangesObserved15","ChangesObserved16","ChangesObserved17", "ChangesObserved18", "ChangesObserved19", "NotTriedProduct", "BrandClaims","TotalSpontaneousLineUpsBrandAwareness","IdealNappyOE","WipeUseFrequency", "WipesBrandAwareness", "WipesBrandPurchase","WipesBrandPurchaseP3M","WipesSubBrandPurchaseP3MPampers", "WipesSubBrandPurchaseP3MJJ","WipesSubBrandPurchaseP3MHuggies","WipesSubBrandPurchaseP3MClicks", "WipesSubBrandPurchaseP3MCuddlers","WipesSubBrandPurchaseP3MPigeon", "WipesSubBrandPurchaseP3MCherubs","ValuePerception1","IdealPremiumNappy","BiggestConcerns","ContentPlatforms","CampaignAbout","CampaignMessage","PampersSubbrandHours","HuggiesSubbrandHours","Q069INVTYPE","Q071INVAWAREPROD","Q072INVTRIALPROD","Q073INVSOAPRODNappies","Q074INVBENEFITPROD","Q075INVTRIALDRIVERSNappies","Q076INVTRIALBARRIERNappies","Q073INVSOAPRODPants","Q075INVBENEFITPROD","Q075INVTRIALDRIVERSPants","Q076INVTRIALBARRIERPants","AwarenessLoviesSubbrands","AwarenessClicksSubbrands","Store","UseOfEachPlatformTiktok","UseOfEachPlatformInstagram","UseOfEachPlatformFacebook","UseOfEachPlatformYouTube","UseOfEachPlatformDSTV","UseOfEachPlatformSmartTV","UseOfEachPlatformOther","PenetrationClicksSubbrandsP4W","PenetrationLoviesSubbrandsP4W","DiaperUsePampers","DiaperUseHuggies","DiaperUseLovies","DiaperUseClicks","PooLeakageBrand","PooLeakagePampers","PooLeakageHuggies","PooLeakageClicks","PooLeakageLovies","PantsDriver","PantsLoyalty","PantsBarriers","MessageRecall1Pampers","MessageRecall2Pampers","MessageRecall3Pampers","MessageRecall4Huggies","ValuePerceptionFeatures","ValuePerceptionNEW","PampersPremiumRecall","PantsIncidenceBrands","PampersKOLrecall")

for (i in 1:length(aftersplit_list)){
  dt7$Total[dt7$Variable %in% aftersplit_list[i]] <- dt7$Total[dt7$Variable %in% beforesplit_list[i]]
}


### SATA questions Dropping BSP variable
dt7 <- dt7[!dt7$Variable %in% c(unique(dt7$Variable)[str_detect(unique(dt7$Variable),"BSP")]),]


# Adding Percent ---------------------------------------------------------------

dt7$Percent <- round(dt7$Count/dt7$Total,2)


# Adding Manufacturer Name -----------------------------------------------------

dt_cat <- readxl::read_xlsx("../../Client Reduced Data/Manufacturer/Manufacturer All Categories.xlsx")
dt_cat$Category <- NULL 

dt8 <- left_join(dt7,dt_cat, by = "Value")

dt8$Manufacturer[dt8$Manufacturer %in% c("",NA,"NA")] <- "N/A"

table(dt8$Manufacturer)


# Further column renaming ------------------------------------------------------

dt8$Month <- NULL ### Drop Month
dt8$Month_Year <- NULL ### Drop Month Year

colnames(dt8) <- colnames(dt8) %>% str_replace_all(c("Variable" = "QuestionName","CreatedDate"="Month"))

dt9 <- subset(dt8, !dt8$QuestionName %in% c("BrandADAwareness.TOM","unaidedbrandadawareness.tom"))

### Adding in category
dt9$Category <- "Diaper"

### Reading renaming file

getwd()

dt_names <- readxl::read_xlsx("../Script/Column_names_renaming_Diaper.xlsx", sheet = "Diaper")

dt9 <- left_join(dt9,dt_names, by = "QuestionName")

dt9$QuestionName[!is.na(dt9$Renamed_QuestionName)] <- dt9$Renamed_QuestionName[!is.na(dt9$Renamed_QuestionName)] 

unique(dt9$QuestionName) ##checking unique renamed question name

dt9 <- dplyr::rename(dt9, "QuestionText" = "Renamed_QuestionText")

dt9$Renamed_QuestionName <- NULL 

# unique(dt9$QuestionText) ##checking unique renamed question text

dt9v1 <- dt9

# Adding MeasureType Qsort and QuestionSort ----------------------------------

dt9v1$MeasureType <- dt9v1$QuestionName ### Create a variable named measure type

unique(dt9v1$QuestionName)

### Transformations on QuestionName
dt9v1$QuestionName <- dt9v1$QuestionName %>% str_replace_all("[A-z]_[A-z][0-9+].[0-9+]. ","")
dt9v1$QuestionName <- dt9v1$QuestionName %>% str_replace_all("[A-z]_[A-z][0-9+.]. ","")
dt9v1$QuestionName <- dt9v1$QuestionName %>% str_replace_all("[A-z]_[A-z][0-9+]. ","")
dt9v1$QuestionName <- dt9v1$QuestionName %>% str_replace_all("[A-z][0-9+]_[0-9+]. ","")
dt9v1$QuestionName <- dt9v1$QuestionName %>% str_replace_all("[A-z]_[A-z]. ","")
dt9v1$QuestionName <- dt9v1$QuestionName %>% str_replace_all("[A-z][0-9+]. ","")
dt9v1$QuestionName <- dt9v1$QuestionName %>% str_replace_all("Z[A-z]. ","")
dt9v1$QuestionName <- dt9v1$QuestionName %>% str_replace_all("[0-9+]. ","")
dt9v1$QuestionName <- dt9v1$QuestionName %>% str_replace_all("[A-z]\\. ","")
dt9v1$QuestionName <- dt9v1$QuestionName %>% str_replace_all("[A-z][0-9+]Diaper","Diaper")

unique(dt9v1$QuestionName)

### Creating QuestionSort variable
dt9v1$QuestionSort <- dt9v1$MeasureType %>% str_extract("([A-z]_[A-z][0-9]+.)|([A-z][0-9]+.)|([0-9]+.)|([A-z]+)")%>% str_replace_all("\\.","")

### Checking unique values extract. Check if we have Question Name not renamed. If this is the case the Qsort value will be in the original variable name.

qsort_length <- aggregate(dt9v1$QuestionSort ~ QuestionSort2, transform(dt9v1$QuestionSort, QuestionSort2 = dt9v1$QuestionSort), FUN=function(x) nchar(unique(x))) 

colnames(qsort_length) <- colnames(qsort_length) %>% str_replace_all("dt9v1\\$QuestionSort","QuestionSort")

### checking question names not renamed. Their length is more than 5
qsort_length$QuestionSort2[qsort_length$QuestionSort >=5]

# Creating ValueSort and cleaning Value column ---------------------------------

### Value Sort variable
dt9v1$ValueSort <- dt9v1$Value %>% str_extract("([A-z]+\\. )") %>% str_replace_all("\\. ","")
unique(dt9v1$ValueSort)

value_length <- aggregate(dt9v1$ValueSort ~ ValueSort2, transform(dt9v1$ValueSort, ValueSort2 = dt9v1$ValueSort), FUN=function(x) nchar(unique(x))) 

colnames(value_length) <- colnames(value_length) %>% str_replace_all("dt9v1\\$ValueSort","ValueSort")

### checking question names not renamed. Their length is more than 5
value_length$ValueSort2[value_length$ValueSort >=3]

### Cleaning value column
dt9v1$Value <- dt9v1$Value %>% str_replace_all("([A-z]+\\. )","")

# Ordering data ----------------------------------------------------------------

col_order <- c("Country","Month","QuestionSort","Category","MeasureType","QuestionName","QuestionText","Value","ValueSort","Manufacturer","Count","Total","Percent")

dt9v2 <- dt9v1[,col_order]

# Ordering data by QuestionSort ValueSort and Date -----------------------------

dt9v2 <- dt9v2[
  with(dt9v2, order(QuestionSort,ValueSort)),
]

dt10 <- dt9v2[order(as.Date(dt9$Month)),]

dt10[is.na(dt10)] <- "N/A"


### Dropping variables not needed BK 20230109

dt10 <- subset(dt10, !dt10$QuestionName %in% c("baby.shower","Copy_AD_8","dailycount",
                                               "nappy.braai","nappybraaibabyshower.baby.shower.for.yourself" ,
                                               "nappybraaibabyshower.nappy.braais.for.partner",
                                               "nappybraaibabyshower.none.of.the.above","pomebrand",
                                               "pomebrandrepeat" ,"pomeclaim", "pomereason.1","pomereason.2",
                                               "pomereason.3","pomereason.4","pomereason.5","pomereason.6",
                                               "soa.expoexhibition","soa.friendsfamilyother.moms" , "soa.other" ,
                                               "soa.other.specify" ,"soa.received.as.gift" ,"soa.social.media", "soa.tv","soa.youtube"))


# Writing final data -----------------------------------------------------------

write.csv(dt10, "../Working/GeoPoll-pg-brand-healthtracker-southafrica-babycare-reduced-feb2026.csv",row.names = F)

# Merge historical and current month data ---------------------------------

dt_hist <- read.csv("../Working/GeoPoll-pg-brand-health-tracker-southafrica-babycare-reduced-dec2015-to-dec2025.csv")

# dt_hist$Month <- format(as.Date(dt_hist$Month,'%m/%d/%Y'),'%Y-%m-%d')

dt_hist$Month <- as.Date(dt_hist$Month)

# dt10$Month <- format(as.Date(dt10$Month,'%m/%d/%Y'),'%Y-%m-%d')

dt10$Month <- as.Date(dt10$Month)

table(dt10$Month)

table(dt_hist$Month)

colnames(dt10)[!colnames(dt10) %in% colnames(dt_hist)]
colnames(dt_hist)[!colnames(dt_hist) %in% colnames(dt10)]

# Final merged data -------------------------------------------------------

dtmerged <- bind_rows(dt_hist,dt10)

dtmerged$Month %>% sort() %>% table()

### Current month check.
dtmerged$Month[dtmerged$Month == "2026-02-01"] %>% table()
dt10$Month[dt10$Month == "2026-02-01"] %>% table()

write.csv(dtmerged,"GeoPoll-pg-brand-health-tracker-southafrica-babycare-reduced-dec2015-to-feb2026.csv",row.names = F)

# Working on BHOD files ----------------------------------------------------

dtmerged1<- dtmerged

dtmerged1$Month1<-dtmerged1$Month

dtmerged1$Date<-dtmerged1$Month

dtmerged1<- dtmerged1 %>% separate(Month1,c( "Year","Month", "day"),sep = "-",)

### Reaming variables as per client template

corrected_sub_form_names <- readxl::read_xlsx("../Script/rename_BHOD.xlsx", 
                                              col_types = "text","Rename")

dt_column_name<- tibble(Old_Name=colnames(dtmerged1))  

dt_column_name<- dt_column_name %>% 
  left_join(corrected_sub_form_names,by=c("Old_Name"="Old_Names"))


dt_column_name<-dt_column_name %>% 
  mutate(New_Name=if_else(is.na(`Suggested Qname`),Old_Name,`Suggested Qname`))

colnames(dtmerged1)<- dt_column_name$New_Name

#### Addding variable calculationType

dtmerged1 <- dtmerged1 %>% mutate(calculationType = case_when(str_detect(Question,"Equity")~"M",
                                                              TRUE~"P") )
count(dtmerged1,calculationType)

### Grouping to P&G and Non-P&G brands
strings <- c("pampers", "Pampers")

dtmerged1 <- dtmerged1 %>% mutate(PGBrand = case_when(str_detect(Answer,paste(strings, collapse = "|"))~"PGY",
                                                      TRUE~"PGN") )

table(dtmerged1$PGBrand)

### Making sure that only equity to have values.

dtmerged1$`Current Month Sum`<- dtmerged1$`Current Month Base`

dtmerged1$`Current Month Sum`[!(dtmerged1$calculationType =="M")]<-""

unique(dtmerged1$`Current Month Sum`[(dtmerged1$calculationType =="M")])


### Recoding Month to String

dtmerged1 <- dtmerged1 %>% mutate(Monthstring = recode(Month,"01"="January", "02"="February", "03"="April", 
                                                       "04"="April", "05"="May", "06"="June", 
                                                       "07"="July", "08"="August", "09"="September", 
                                                       "10"="October", "11"="November", "12"="December"))

count(dtmerged1,Monthstring)

dtmerged1 <- dtmerged1 %>% 
  mutate(Month_Year=paste(Monthstring,Year,sep = "'"))

# ### Adding grouping variables
# 
# # install.packages("zoo")
# library(zoo)
# 
# dtmerged1<- dtmerged1 %>% 
#   mutate(Rolling=case_when(Month_Year %in% c("July'2021","August'2021","September'2021")~"JAS21",
#                            Month_Year %in% c("October'2021","November'2021","December'2021")~"OND21",
#                            Month_Year %in% c("January'2022","February'2022","April'2022")~"JFM22",
#                            Month_Year %in% c("April'2022","May'2022","June'2022")~"AMJ22",
#                            Month_Year %in% c("July'2022","August'2022","September'2022")~"JAS22",
#                            TRUE~"NONE"))
# 
# table(dtmerged1$Rolling,exclude = NULL)
# 
# ### Numeric Rolling for sorting
# 
# dtmerged1<- dtmerged1 %>% 
#   mutate(Rolling_Num=case_when(Rolling=="JAS21"~1,
#                                Rolling=="OND21"~2,
#                                Rolling=="JFM22"~3,
#                                Rolling=="AMJ22"~4,
#                                Rolling=="JAS22"~5))
# 
# plyr:: count(dtmerged1,"Rolling_Num")
# 
# ### Calculating the variable "Three Month Count"
# 
# dtmerged1<-dtmerged1 %>%
#   group_by(Question,Answer,Rolling_Num) %>%
#   arrange(Date, .by_group=TRUE) %>%
#   mutate(`Three Month Count`=rollapplyr(`Current Month Count`, 3, sum, partial=TRUE))
# 
# ### Calculating the variable "Three Month Sum"
# 
# dtmerged1<-dtmerged1 %>%
#   group_by(Question,Answer,Rolling_Num) %>%
#   arrange(Date, .by_group=TRUE) %>%
#   mutate(`Three Month Sum`=rollapplyr(`Current Month Base`, 3, sum, partial=TRUE))
# 
# ### Calculating the variable "Current Month Variance"
# 
# dtmerged1<-dtmerged1 %>%
#   group_by(Question,Answer,Rolling_Num) %>%
#   arrange(Date, .by_group=TRUE) %>%
#   mutate(`Current Month Variance`=`Current Month Count`-lag(`Current Month Count`,1))
# 
# ### Calculating the variable "Three Month Variance"
# 
# dtmerged1<-dtmerged1 %>%
#   group_by(Question,Answer,Rolling_Num) %>%
#   arrange(Date, .by_group=TRUE) %>%
#   mutate(`MaxValueDiff`= max(`Three Month Count`))
# 
# 
# dtmerged1<-dtmerged1 %>%
#   group_by(Question,Answer,Rolling_Num) %>%
#   arrange(Rolling, .by_group=TRUE) %>%
#   mutate(`Three Month Variance`= max(MaxValueDiff)- lag(max(MaxValueDiff),1))

dtmerged1 <- dtmerged1 %>%
  tibble::add_column(`Three Month Count` = "",
                     `Three Month Sum` = "",
                     `Current Month Sum` = "",
                     `Current Month Variance` = "",
                     `Three Month Variance` = "",
                     `Three Month Base` = "")


### Core Sample


listarrange <- data.frame(list= c("CountryName","Question","Category","PGBrand","Answer","Current Month Count","Three Month Count",
                                  "Current Month Sum","Three Month Sum","Current Month Variance","Three Month Variance", 
                                  "Year","Month","Current Month Base","Three Month Base","calculationType"))

dtmerged1_core <- select(dtmerged1,pull(listarrange))


# write.csv(dtmerged1_core,"../../../../../BHOD All//Core Sample/core-sample-aug2021-to-June2025.csv",row.names = F)

### Market Sample

list_samp <- unique(dtmerged1$Question)[str_detect(unique(dtmerged1$Question),"(Seen Advert)|(Brand Seen in Advert)|(Copy Awareness )|(Copy Atribution)|(Copy Attribution)|(Brand Advert on TV)|(Brand Top of Mind)|(Unaided brand awareness (UBA))|(Brands Spontaneously Mentioned)|(Aided Brand Awareness)|(Unaided Brand Ad Awareness)|(Aided Brand Ad Awareness)|(PurchaseIntent)|(Brands Spontaneously Mentioned)|(Unaided Advertising Awareness)|(Aided Advertising Awareness)")]
list_samp


dtmerged1_market <- dtmerged1[dtmerged1$Question %in% (list_samp),]


dtmerged1_market <- dtmerged1_market %>%
  tibble::add_column(`questionGroupName` = "MARKETING ACTIVITY",
                     `region` = "Africa",
                     `productCategory` = "",
                     `Campaignname` = "",
                     #`respBase1M` = "",
                     `Three Month Base` = "",
                     #`respCount1M` = "",
                     `respBase3M` = "",
                     `respCount3M` = "",
                     `Cmin` = "",
                     `Cmax` = "",
                     `Clow`= "",
                     `Ctop` = "",
                     `Ctrp` = "",
                     `Xar` = "",
                     `TypeofAd` = "")




dtmerged1_market$questionNumber <- dtmerged1_market$Question


list_inaware <-  unique(dtmerged1_market$Question)[str_detect(unique(dtmerged1_market$Question),"(Brand Top of Mind)|(Unaided brand awareness (UBA))|(Brands Spontaneously Mentioned)|(Aided Brand Awareness)|(Unaided Brand Ad Awareness)|(Aided Brand Ad Awareness)|(Brands Spontaneously Mentioned)|(Unaided Advertising Awareness)|(Aided Advertising Awareness)|(Aided Advertising Awareness)")]
dtmerged1_market$questionNumber[dtmerged1_market$questionNumber %in% list_inaware] <- "IN_AWARE"


list_cba <-  unique(dtmerged1_market$Question)[str_detect(unique(dtmerged1_market$Question),"(Copy Atribution)|(Copy Attribution)|(Brand Advert on TV)|(Brand Seen in Advert)")]
dtmerged1_market$questionNumber[dtmerged1_market$questionNumber %in% list_cba] <- "CBA"


list_inpi <-  unique(dtmerged1_market$Question)[str_detect(unique(dtmerged1_market$Question),"(PurchaseIntent)")]
dtmerged1_market$questionNumber[dtmerged1_market$questionNumber %in% list_inpi] <- "IN_PI"


list_mktaware <-  unique(dtmerged1_market$Question)[str_detect(unique(dtmerged1_market$Question),"(Seen Advert)|(Copy Awareness)|(Seen Advert on TV)")]
dtmerged1_market$questionNumber[dtmerged1_market$questionNumber %in% list_mktaware] <- "MKT_AWARE"


table(dtmerged1_market$questionNumber, exclude = NULL)


dtmerged1_market <- dtmerged1_market %>% mutate(SortOrder = recode(questionNumber,"MKT_AWARE"="1", "CBA"="2", "IN_AWARE"="3", 
                                                                   "IN_TRY"="4", "IN_PI"="5"))

colnames(dtmerged1_market) <- colnames(dtmerged1_market) %>% str_replace_all(c("CountryName"="country","Category"="productCategory",
                                                                               "PGBrand"="PandGBrand","Date"="respDate",
                                                                               "Question"="questionText",
                                                                               "Current Month Base"="respBase1M",
                                                                               "Current Month Count"="respCount1M"))

dtmerged1_market <- dtmerged1_market %>% mutate(PandGBrand = recode(PandGBrand,"PGY"="TRUE", "PGN"="FALSE"))

table(dtmerged1_market$PandGBrand, exclude = NULL)


listarrange <- data.frame(list= c("country","region","productCategory","Answer","PandGBrand","questionNumber",
                                  "questionGroupName","questionText","calculationType","respBase1M","respDate", 
                                  "SortOrder","Campaignname","respCount1M","respBase3M","respCount3M","Cmin","Cmax",
                                  "Clow","Ctop","Ctrp","Xar","TypeofAd"))

dtmerged1_market <- select(dtmerged1_market,pull(listarrange))


### Adding Campaign name

list_campname <- c(list_mktaware,list_cba)

dtmerged1_market$Campaignname[dtmerged1_market$questionText %in% list_campname] <- dtmerged1_market$questionText[dtmerged1_market$questionText %in% list_campname]

unique(dtmerged1_market$Campaignname)

dtmerged1_market$Campaignname <- dtmerged1_market$Campaignname %>% str_extract("\\((\\w|\\W){1,}") %>% str_replace_all("\\)\\)",")")

unique(dtmerged1_market$Campaignname)

dtmerged1_market$Campaignname <-   dtmerged1_market$Campaignname %>% str_replace_all("(No New)","[No New]") %>% str_replace_all(c("\\("="","\\)"="")) %>% str_replace_all(c("\\["="(","\\]"=")"))

dtmerged1_market$Campaignname <-   dtmerged1_market$Campaignname %>% str_replace_all("Pants TVC Dart 0 Black corrected name","Pants TVC (Dart 0 Black) corrected name)") %>% str_replace_all("Premium Care Boltfrog 6 White corrected name","Premium Care (Boltfrog 6 White) corrected name") %>% str_replace_all(" Pampers Double Protection Pants","Pampers Double Protection Pants") %>% str_replace_all("Pampers Double Protection Pants _ Moms Testimonial_Not just for potty training, switch at Size Copy","Pampers Double Protection Pants_Moms Testimonial_Not just for potty training, switch at Size 3! Copy")

unique(dtmerged1_market$Campaignname)

### Adding brandName

dtmerged1_market$brandName[dtmerged1_market$questionText %in% list_inaware] <- dtmerged1_market$questionText[dtmerged1_market$questionText %in% list_inaware]

dtmerged1_market$brandName[!dtmerged1_market$brandName %in% c("N/A","NA",NA,"")] <- paste0("Total",dtmerged1_market$productCategory[!dtmerged1_market$brandName %in% c("N/A","NA",NA,"")])

unique(dtmerged1_market$brandName)

dtmerged1_market <- dtmerged1_market %>%
  relocate("brandName", .after = "Answer")

### read the latest PI analysis file

# dt_pi <- readxl::read_xlsx("../../Client Facing/PG_SA_Babycare_PI_Analysis_2024_02_28.xlsx")

sample_list <- map(set_names(excel_sheets("../../Client Facing/PG_SA_Babycare_PI_Analysis_February_2026_03_10.xlsx")),
                   read_excel, path = "../../Client Facing/PG_SA_Babycare_PI_Analysis_February_2026_03_10.xlsx", col_types = "text")


dt_pi2 <- tibble("Category" = "","Country" = "",
                 "Brand" = "","Copy Name" = "",
                 "Tracking Month" = "", "AD" = "",
                 "Top1 Box PI" = "","Top2 Box PI" = "",
                 "Ad recall" = "","Brand Linkage" = "",
                 "Tertile classification" = "")


for ( i in seq_along(sample_list)){
  
  list1 <- sample_list[[i]]
  
  dt_pi2_red <- list1 %>% 
    select(`Category`, `Country`,
           `Brand`,`Copy Name`,
           `Tracking Month`,`AD`,
           `Top1 Box PI`,`Top2 Box PI`,
           `Ad recall`,`Brand Linkage`,
           `Tertile classification`)
  
  dt_pi2 <- dt_pi2 %>% bind_rows(dt_pi2_red)
  
}

dt_pi2 <- dt_pi2[-c(1),]

dt_pi2 <- subset(dt_pi2,!dt_pi2$Category %in% c("N/A","",NA,"NA"))

dt_pi2 <- select(dt_pi2,c("Brand","Copy Name","Tracking Month"))

dt_pi2$`Tracking Month` <- dt_pi2$`Tracking Month` %>% str_replace_all(c("\\ "="",'\"'="'"))

dt_pi3 <- dt_pi2 %>% separate(`Tracking Month`,c("Month","Year"),sep = "'",)

dt_pi4 <- dt_pi3 %>% mutate(Month = recode(Month,"January"="01", "February"="02","Februaryr"="02","Feb"="02","March"="03", 
                                           "April"="04", "May"="05", "June"="06", 
                                           "July"="07", "August"="08", "September"="09","Sep"="09", 
                                           "October"="10", "November"="11","Nov"="11", "December"="12",
                                           "December "="12"))
unique(dt_pi4$Month)

dt_pi4$Year <- paste0("20",dt_pi4$Year)

dt_pi4$Day <- paste0("01")

dt_pi5 <- dt_pi4 %>% 
  mutate(respDate=paste(Year,Month,Day,sep = "-"))

colnames(dt_pi5) <- colnames(dt_pi5) %>% str_replace_all(c("Copy Name"="Campaignname"))

dt_pifin <- select(dt_pi5,c("respDate","Campaignname","Brand"))

dtmerged1_market$respDate <- as.character(dtmerged1_market$respDate)

dtmerged1_marketfin <- dtmerged1_market %>% left_join(dt_pifin, by =c("respDate","Campaignname"))

dtmerged1_marketfin$brandName[dtmerged1_marketfin$brandName %in% c("N/A","NA",NA,"")] <-  dtmerged1_marketfin$Brand[dtmerged1_marketfin$brandName %in% c("N/A","NA",NA,"")]
unique(dtmerged1_marketfin$brandName)

### BrandName check
unique(dtmerged1_marketfin$questionNumber[dtmerged1_marketfin$brandName %in% c("N/A","NA",NA,"")]) 

### write.csv(dtmerged1_marketfin, "BrandName Check.csv")

### Should only have "IN_PI"

dtmerged1_marketfin$Brand <- NULL

# write.csv(dtmerged1_marketfin,"../../../../../BHOD All/Market Sample/Reduced-market-aug2021-to-June2025.csv",row.names = F)
