
# Clear the environment --------------------------------------------------------

rm(list = ls())

start_time = Sys.time()


# Encoding UTF-8 ---------------------------------------------------------------

source.utf8 <- function(f) {
  l <- readLines(f, encoding="UTF-8")
  eval(parse(text=l),envir=.GlobalEnv)
}

# Load packages and set working directory---------------------------------------


pkg <- "pacman"


if(!(pkg %in% installed.packages()[,1])){install.packages(pkg)}

pacman::p_load("Rcpp","openxlsx","readxl","data.table","stringr","tidyr","dplyr","lubridate","hms")

# install.packages('Rcpp')


setwd ("~/../Desktop/P&G/25-26 FY/South Africa/P&G SA Babycare BHT FY 25-26/Data/Wave 4/Updating GBS/Working")


file_path <- "Desktop/P&G/25-26 FY/South Africa/P&G SA Babycare BHT FY 25-26/Data/Wave 4/Updating GBS/Working"

sub_form_file_name <-  "GP_PG_SA_Baby Care_QR feb updated V2.xlsx"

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


# Reading Old Month data -------------------------------------------------------

old <- readxl::read_xlsx("../Working/Geopoll_P&G_SA_Babycare_Aug2021_Dec2025_Dash_Final.xlsx", col_types = "text")

# Reading current month data ---------------------------------------------------

curr_month <- readxl::read_xlsx("../../Internal/GP_PG_SA_Baby Care_February'2026_Data_Final (n=200).xlsx", sheet = "Data", col_types = "text")


### Drop Equity attributes with None
curr_month <- curr_month %>% select(-matches("^EquityAttributes_.*_None$"))

### Drop un-coded columns
curr_month <- curr_month %>% select(-contains("_Uncoded"))

### Drop other unnecessary columns
curr_month$SpontaneousBrandAwareness <- NULL
curr_month$SpontaneousLineUpsBrandAwareness <- NULL
curr_month$`PenetrationPampersSubBrandsP7D_ Pampers Ultra Skin Comfort/Aloe Nappies` <- NULL


# Re-naming SATA -------------------------------------------------


### Equity

list_rep <- colnames(select(curr_month,contains("equity")))
list_rep

equity <- data.table(equitylist = c("Is a brand I can trust","Provides the best protection for my baby's skin","Helps keep my baby dry even overnight",
                                    "Provides the best leakage protection","Cares for my baby's happy/ healthy development",
                                    "Provides the most comfortable fit for my baby","Has the most delightful and cute designs","Is environmentally friendly",
                                    "Is recommended by experts","Is recommended by moms"))

equity$no <- c("1", "2", "3", "4", "5", "6", "7", "8", "9", "10") ###Skipping one number to avoid conflicting

equity$list2 <- equity$equitylist

for(i in 1:nrow(equity)){
  colnames(curr_month)[colnames(curr_month) %in% list_rep] <- colnames(curr_month)[colnames(curr_month) %in% list_rep] %>% str_replace_all(equity$list2[i],as.character(equity$no[[i]]))
}

colnames(select(curr_month,contains("equity")))


colnames(curr_month)[duplicated(colnames(curr_month))]


colnames(curr_month) <- str_replace_all(colnames(curr_month),"(\\_|:.)",".") %>% str_to_lower()
colnames(curr_month) <- str_replace_all(colnames(curr_month),"(9\\/10)","9of10")
colnames(curr_month) <- str_replace_all(colnames(curr_month),"(\\/)","")
colnames(curr_month) <- str_replace_all(colnames(curr_month),"(\\#1)","No.1")
colnames(curr_month) <- str_replace_all(colnames(curr_month),"(99%)","99perc")
colnames(curr_month) <- str_replace_all(colnames(curr_month),"(\\+)","")
colnames(curr_month) <- str_replace_all(colnames(curr_month),"\\(","")
colnames(curr_month) <- str_replace_all(colnames(curr_month),"\\)","")
colnames(curr_month) <- str_replace_all(colnames(curr_month),"\\’","")
colnames(curr_month) <- str_replace_all(colnames(curr_month),"jj.johnson & johnson","jj.j.and.j")
colnames(curr_month) <- str_replace_all(colnames(curr_month),"johnson & johnson","johnson.and.johnson")
colnames(curr_month) <- str_replace_all(colnames(curr_month),"clicks.clicks – made for baby – mild","clicks.clicks.made.for.baby")
colnames(curr_month) <- str_replace_all(colnames(curr_month),"clicks.clicks – made for baby – mild","clicks.clicks.made.for.baby")
colnames(curr_month) <- str_replace_all(colnames(curr_month),"clicks – made for baby","clicks.made.for.baby")
colnames(curr_month) <- str_replace_all(colnames(curr_month),"clicks made 4 baby","clicks.made.for.baby")
colnames(curr_month) <- str_replace_all(colnames(curr_month),"always - for every diaper change","always.for.every.diaper.change")
colnames(curr_month) <- str_replace_all(colnames(curr_month),"wipeusefrequency.never - i use clothcotton and water","wipeusefrequency.never.i.use")
colnames(curr_month) <- str_replace_all(colnames(curr_month),"wipessubbrandpurchasep3m.cherubs.cherubs.eco.friendly.fragrance.free","wipessubbrandpurchasep3m.cherubs.cherubs.eco.friendly.fragrance")
colnames(curr_month) <- str_replace_all(colnames(curr_month),"ratemostusedwipebrand.cherubs.cherubs.eco.friendly.fragrance.free","ratemostusedwipebrand.cherubs.cherubs.eco.friendly.fragrance")
colnames(curr_month) <- str_replace_all(colnames(curr_month),"valueperception1 ","valueperception1")
colnames(curr_month) <- str_replace_all(colnames(curr_month)," - inv",".inv")
colnames(curr_month) <- str_replace_all(colnames(curr_month),"dischem baby things","dischembabythings")
colnames(curr_month) <- str_replace_all(colnames(curr_month),"babysteps","baby.steps")



#colnames(select(curr_month,contains("valueperception1")))

#Adding Month,Year Variables

curr_month$month <- "February"
curr_month$month_year <- "February'26"
curr_month$year <- "2026"

#Working on current month variables to match the old variables

curr_month_renamed <- dplyr::rename (curr_month , babies03whohaventfinishedtoilettraining = `parentguardianofbabies0-3whohaven'tfinishedtoilettraining`)
curr_month_renamed <- dplyr::rename (curr_month_renamed , household.income = householdincome)
curr_month_renamed <- dplyr::rename (curr_month_renamed , age.group = `age group`)
#curr_month_renamed <- dplyr::rename (curr_month_renamed , youngestchildage = `youngestchild age`)
curr_month_renamed <- dplyr::rename (curr_month_renamed , unaidedbrandawareness.tom = `unaidedbrandawareness-tom`)



#curr_month_renamed <- dplyr::rename (curr_month_renamed , spontaneousbrandawareness.hi.baby = `spontaneousbrandawareness.hi baby`)

#curr_month_renamed <- dplyr::rename (curr_month_renamed , unaidedbrandadawareness.tom = `unaidedbrandadawareness-tom`)

#curr_month_renamed <- dplyr::rename (curr_month_renamed , seendiaperadverton.tv1 = seendiaperadvertontv1)
#curr_month_renamed <- dplyr::rename (curr_month_renamed , seendiaperadverton.tv2 = seendiaperadvertontv2)
#curr_month_renamed <- dplyr::rename (curr_month_renamed , spontaneousbrandawareness.hi.baby  = `spontaneousbrandawareness.hibaby`)




colnames(curr_month_renamed) <- colnames(curr_month_renamed) %>% str_replace_all(c("spontaneousbrandawareness.retailer.brand"="spontaneousbrandawareness.retailerbrand","spontaneousbrandawareness.my.baby"="spontaneousbrandawareness.mybaby","spontaneousbrandadawareness.my.baby"="spontaneousbrandadawareness.mybaby","spontaneouslineupsbrandawareness\\.pampers sleep \\& play"="spontaneouslineupsbrandawareness.pampers sleep.play","spontaneouslineupsbrandawareness.pampers.baby\\-dry"="spontaneouslineupsbrandawareness.pampers.babydry","spontaneousbrandawareness\\.johnson\\'s"="spontaneousbrandawareness.johnsons","spontaneousbrandawareness.tiny.tots"="spontaneousbrandawareness.tinytots"))





colnames(curr_month_renamed) <- colnames(curr_month_renamed) %>% str_replace_all("hi baby","hi.baby")
colnames(curr_month_renamed) <- colnames(curr_month_renamed) %>% str_replace_all("\\s",".")
colnames(curr_month_renamed) <- colnames(curr_month_renamed) %>% str_replace_all("\\/","")
colnames(curr_month_renamed) <- colnames(curr_month_renamed) %>% str_replace_all("disposable.diaper.with.fastening.tape","disposable")
colnames(curr_month_renamed) <- colnames(curr_month_renamed) %>% str_replace_all("skin.reaction.redness.or.irritation","skin.reaction.redness.or")
colnames(curr_month_renamed) <- colnames(curr_month_renamed) %>% str_replace_all("did.not.stick.properly..they.came.loose","did.not.stick.properly")
colnames(curr_month_renamed) <- colnames(curr_month_renamed) %>% str_replace_all("youngestchildage","youngestchild.age")
curr_month_renamed <- reshape::rename(curr_month_renamed, c("youngestchild.age"="youngestchildage")) 

#colnames(curr_month_renamed) <- colnames(curr_month_renamed) %>% str_replace_all("equity.","equityattributes.")
curr_month_renamed <- reshape::rename(curr_month_renamed, c("diapersize.20-diaper.count"="diapersize.20.diaper.count"))


colnames(curr_month_renamed) <- colnames(curr_month_renamed) %>% str_replace_all(c("messagerecallhuggies.active.liquid.distribution.channels.reduce.sagging"="messagerecallhuggies.active.liquid.distribution.channels.reduce","nottriedproduct.i.already.have.enough.stock.with.me.and.might.buy.this.in.my.next.purchase"="nottriedproduct.i.already.have.enough.stock.with.me.and.might","nottriedproduct.i.am.satisfied.with.my.current.brand.and.see.no.reason.to.change"="nottriedproduct.i.am.satisfied.with.my.current.brand","nottriedproduct.my.required.diaper.size.is.not.available.in.this.pack"="nottriedproduct.my.required.diaper.size.is.not.available","nottriedproduct.have.got.better.offer.on.other.brands."="nottriedproduct.have.got.better.offer.on.other.brands","sleep.&.play"="sleep.play","pampers.baby-dry"="pampers.babydry","pull-up.pants"="pullup.pants","huggies.snug.&.dry"="huggies.snug.dry","retailer.brand.s.disposable"="retailer.brands.disposable","messagerecallpampers3.mom.is.sharing.her.experience.of.using.pants.diaper"="messagerecallpampers3.mom.is.sharing.her.experience","messagerecallpampers5.mom.is.sharing.her.experience.of.using.pants.diaper"="messagerecallpampers5.mom.is.sharing.her.experience","huggies.extra.care..nappies"="huggies.extra.care.nappies","messagerecallpampers5.protect.baby\\'s.skin"="messagerecallpampers5.protect.babys.skin","keeps.baby\\'s.skin.comfy.and.dry"="keeps.babys.skin.comfy.and.dry","has.anti\\-rash.shield.with.aloe"="has.antirash.shield.with.aloe","spontaneousbrandawareness.pull\\-ups"="spontaneousbrandawareness.pullups","contentplatforms.others.\\-.mention"="contentplatforms.others.mention","contentplatforms.other.\\[specify\\]"="contentplatforms.other.specify"))

colnames(curr_month_renamed) <- colnames(curr_month_renamed) %>% str_replace_all(c("age.1"="age","other specify"="otherspecify","ultra.skin.comfortaloe.nappies"="ultra.skin.comfortaloe.n"))






colnames(curr_month_renamed) <- colnames(curr_month_renamed) %>% str_replace_all(c("q073.inv.soa.prod.nappies.social.media.like.facebookinstagramtiktok.etc"="q073.inv.soa.prod.nappies.social.media.like.facebookinstagramtik",
"q075.inv.trial.drivers.nappies.i.have.always.been.using.this.product"="q075.inv.trial.drivers.nappies.i.have.always.been.using.this.pro",
"q075.inv.trial.drivers.nappies.a.friend.recommended.the.product.to.me"="q075.inv.trial.drivers.nappies.a.friend.recommended.the.product",
"q075.inv.trial.drivers.nappies.i.saw.an.ad.on.tv.that.made.me.want.to.try.it"="q075.inv.trial.drivers.nappies.i.saw.an.ad.on.tv.that.made.me",
"q075.inv.trial.drivers.nappies.i.saw.an.ad.on.youtube.that.made.me.want.to.try.it"="q075.inv.trial.drivers.nappies.i.saw.an.ad.on.youtube.that.made",
"q075.inv.trial.drivers.nappies.i.trust.this.brand.and.wanted.to.try.their.new.product"="q075.inv.trial.drivers.nappies.i.trust.this.brand.and.wanted.to",
"q075.inv.trial.drivers.nappies.marketing.activities.in.store.made.me.want.to.try.it"="q075.inv.trial.drivers.nappies.marketing.activities.in.store.mad",
"q075.inv.trial.drivers.nappies.i.got.a.free.sample.from.someone.to.try.it"="q075.inv.trial.drivers.nappies.i.got.a.free.sample.from.someone",
"q075.inv.trial.drivers.nappies.i.saw.an.influencer.on.instagramtiktok.talk.about.it.that.made.me.want.to.try.it"="q075.inv.trial.drivers.nappies.i.saw.an.influencer.on.instagram",
"q075.inv.trial.drivers.nappies.it.would.give.protection.against.leakages"="q075.inv.trial.drivers.nappies.it.would.give.protection.againstl",
"q075.inv.trial.drivers.nappies.it.would.give.protection.against.rashes"="q075.inv.trial.drivers.nappies.it.would.give.protection.againstr",
"q075.inv.trial.drivers.nappies.it.had.lotion.with.aloe.vera.in.it"="q075.inv.trial.drivers.nappies.it.had.lotion.with.aloe.vera.in",
"q076.inv.trial.barrier.nappies.i.am.satisfied.with.my.current.brand"="q076.inv.trial.barrier.nappies.i.am.satisfied.with.my.current",
"q076.inv.trial.barrier.nappies.i.prefer.a.different.variant.of.pampers"="q076.inv.trial.barrier.nappies.i.prefer.a.different.variant.of",
"q076.inv.trial.barrier.nappies.would.cause.a.rash.on.my.baby's.skin"="q076.inv.trial.barrier.nappies.would.cause.a.rash.on.my.baby",
"q076.inv.trial.barrier.nappies.no.trial.pack.availableno.sampling"="q076.inv.trial.barrier.nappies.no.trial.pack.availableno.samp",
"q076.inv.trial.barrier.nappies.was.not.available.in.my.baby's.size"="q076.inv.trial.barrier.nappies.was.not.available.in.my.baby",
"q073.inv.soa.prod.pants.social.media.like.facebookinstagramtiktok.etc"="q073.inv.soa.prod.pants.social.media.like.facebookinstagramtik",
"q075.inv.trial.drivers.pants.i.have.always.been.using.this.product"="q075.inv.trial.drivers.pants.i.have.always.been.using.this.prod",
"q075.inv.trial.drivers.pants.a.friend.recommended.the.product.to.me"="q075.inv.trial.drivers.pants.a.friend.recommended.the.product",
"q075.inv.trial.drivers.pants.i.saw.an.ad.on.tv.that.made.me.want.to.try.it"="q075.inv.trial.drivers.pants.i.saw.an.ad.on.tv.that.made.me.want",
"q075.inv.trial.drivers.pants.i.saw.an.ad.on.youtube.that.made.me.want.to.try.it"="q075.inv.trial.drivers.pants.i.saw.an.ad.on.youtube.that.made",
"q075.inv.trial.drivers.pants.i.trust.this.brand.and.wanted.to.try.their.new.product"="q075.inv.trial.drivers.pants.i.trust.this.brand.and.wanted.to",
"q075.inv.trial.drivers.pants.marketing.activities.in.store.made.me.want.to.try.it"="q075.inv.trial.drivers.pants.marketing.activities.in.store.made",
"q075.inv.trial.drivers.pants.i.got.a.free.sample.from.someone.to.try.it"="q075.inv.trial.drivers.pants.i.got.a.free.sample.from.someone",
"q075.inv.trial.drivers.pants.i.saw.an.influencer.on.instagramtiktok.talk.about.it.that.made.me.want.to.try.it"="q075.inv.trial.drivers.pants.i.saw.an.influencer.on.instagramtik",
"q075.inv.trial.drivers.pants.it.would.give.protection.against.leakages"="q075.inv.trial.drivers.pants.it.would.give.protection.againstl",
"q075.inv.trial.drivers.pants.it.would.give.protection.against.rashes"="q075.inv.trial.drivers.pants.it.would.give.protection.againstr",
"q076.inv.trial.barrier.pants.i.am.satisfied.with.my.current.brand"="q076.inv.trial.barrier.pants.i.am.satisfied.with.my.current.b",
"q076.inv.trial.barrier.pants.i.prefer.a.different.variant.of.pampers"="q076.inv.trial.barrier.pants.i.prefer.a.different.variant.of.pam",
"q076.inv.trial.barrier.pants.would.cause.a.rash.on.my.baby's.skin"="q076.inv.trial.barrier.pants.would.cause.a.rash.on.my.baby",
"q076.inv.trial.barrier.pants.i.thinks.pants.are.for.potty.training"="q076.inv.trial.barrier.pants.i.thinks.pants.are.for.potty.train",
"q076.inv.trial.barrier.pants.i.tried.but.did.not.like.using.with.pants"="q076.inv.trial.barrier.pants.i.tried.but.did.not.like.using.with",
"q076.inv.trial.barrier.pants.putting.it.on.and.removing.was.very.difficult"="q076.inv.trial.barrier.pants.putting.it.on.and.removing.was.very",
"pampers.aloe.pullups.pampers.ultra.skin.comfort.pants"="pampers.aloe.pullups.ultra.pants",
"useofeachplatform.smart.tv.netflix..ott..prime..etc."="useofeachplatform.smart.tv",
".online.shopping.-.woolies.dash..pnp.asap..dischem.delivered..clicks.online..spar2u"=".online.shopping",
"pampers.aloe.nappies..ultra.skin.comfort.nappies"="pampers.aloe.nappies.ultra.nappie",
".in-store.sales.representative"=".instore.sales.representative",
".anti-rash.shield"=".antirash.shield",
"smart.tv.netflix..ott..prime..etc"="smart.tv",
# "penetrationpamperssubbrandsp4w.pampers.aloe.nappies.ultra.nappie"="penetrationpamperssubbrandsp4w.pampers.ultra.skin.comfortaloe.n",
# "penetrationpamperssubbrandsp4w.pampers.aloe.pullups.ultra.pants"="penetrationpamperssubbrandsp4w.pampers.ultra.skin.comfort.pants",
# "penetrationpamperssubbrandsp7d.pampers.aloe.nappies.ultra.nappie"="penetrationpamperssubbrandsp7d.pampers.ultra.skin.comfortaloe.n",
# "penetrationpamperssubbrandsp7d.pampers.aloe.pullups.ultra.pants"="penetrationpamperssubbrandsp7d.pampers.ultra.skin.comfort.pants",
"considerationpampers.pampers.aloe.nappies.ultra.nappie"="considerationpampers.pampers.ultra.skin.comfortaloe.n",
"considerationpampers.pampers.aloe.pullups.ultra.pants"="considerationpampers.pampers.ultra.skin.comfort.pants"))

colnames(curr_month_renamed) <- colnames(curr_month_renamed) %>% str_replace_all("\\'","")


colnames(select(curr_month,contains("inadvert")))

### Replacements on AD copies to match old data naming

### seen advert
colnames(select(old,contains("seen")))
colnames(select(curr_month_renamed,contains("seen")))

curr_month_renamed <- curr_month_renamed %>% dplyr::rename(c(
  "seendiaperadverton.tv1"="seenad.breatheinbreatheout",
  "seendiaperadverton.tv2"="seenad.producttour",
  "seendiaperadverton.tv3"="seenad.tapedfailure",
  "seendiaperadverton.tv4"="seenad.huggiesgoldsoftskin"))


colnames(select(old,contains("seen")))
colnames(select(curr_month_renamed,contains("seen")))

###brand in advert
colnames(select(old,contains("inadvert")))
colnames(select(curr_month_renamed,contains("inadvert")))

curr_month_renamed <- curr_month_renamed %>% dplyr::rename(c(
  "diaperbrandinadvert1"="brandinadvert.breatheinbreatheout",
  "diaperbrandinadvert2"="brandinadvert.producttour",
  "diaperbrandinadvert3"="brandinadvert.tapedfailure",
  "diaperbrandinadvert4"="brandinadvert.huggiesgoldsoftskin"))

colnames(select(old,contains("inadvert")))
colnames(select(curr_month_renamed,contains("inadvert")))

###purchase intent
colnames(select(old,contains("intent")))
colnames(select(curr_month_renamed,contains("intent")))


curr_month_renamed <- curr_month_renamed %>% dplyr::rename(c(
  "purchaseintent1"="purchaseintent.breatheinbreatheout",
  "purchaseintent2"="purchaseintent.producttour",
  "purchaseintent3"="purchaseintent.tapedfailure",
  "purchaseintent4"="purchaseintent.huggiesgoldsoftskin"))


colnames(select(old,contains("intent")))
colnames(select(curr_month_renamed,contains("intent")))


###messagerecall
colnames(select(old,contains("messagerecall")))
colnames(select(curr_month_renamed,contains("messagerecall")))


colnames(curr_month_renamed) <- colnames(curr_month_renamed) %>% str_replace_all(c(
  "messagerecall.breatheinbreatheout"="messagerecall1",
  "messagerecall.producttour"="messagerecall2",
  "messagerecall.tapedfailure"="messagerecall3",
  "messagerecall.huggiesgoldsoftskin"="messagerecall4"))


colnames(curr_month_renamed) <- colnames(curr_month_renamed) %>% str_replace_all(c(
  "allows.babys.skin.breathe."="allows.babys.skin.breathe",
  "allows.babys.skin.to.breathe."="allows.babys.skin.to.breathe",
  "offers.ultra.skin.comfort.to.babies"="offers.ultra.skin.comfort.to",
  "is.made.from.organic.material"="is.made.from.organic.materia",
  "has.launched.new.and.improved.nappies"="has.launched.new.and.improved.nappie"))

colnames(select(old,contains("messagerecall")))
colnames(select(curr_month_renamed,contains("messagerecall")))

### Renamings
curr_month_renamed <- curr_month_renamed %>%
  rename(
    `awarenesspamperssubbrands.pampers.aloe.pullups.ultra.pants` =
      `awarenesspamperssubbrands.pampers.aloe.pullups.ultra.skin.comfort.pants`,
    
    `penetrationpamperssubbrandsp3m.pampers.aloe.pullups.ultra.pants` =
      `penetrationpamperssubbrandsp3m.pampers.aloe.pullups.ultra.skin.comfort.pants`,
    
    `penetrationpamperssubbrandsp4w.pampers.aloe.pullups.ultra.pants` =
      `penetrationpamperssubbrandsp4w.pampers.aloe.pullups.ultra.skin.comfort.pants`,
    
    `pantsbarriers.i.dont.know.what.is.different.between.pants.and.re` =
      `pantsbarriers.i.dont.know.what.is.different.between.pants.and.regular.diaper`,
    
    `pantsbarriers.i.dont.like.using.pants.in.winters.because.its.dif` =
      `pantsbarriers.i.dont.like.using.pants.in.winters.because.its.difficult.to.change.the.baby`,
    
    `considerationpampers.pampers.aloe.pullups.ultra.pants` =
      `considerationpampers.pampers.aloe.pullups.ultra.skin.comfort.pants`,
    
    `useofeachplatform.tiktok.watch.influencer.videos` =
      `useofeachplatform.tiktok.watch.inflencer.videos`,
    
    `useofeachplatform.instagram.watch.influencer.videos` =
      `useofeachplatform.instagram.watch.inflencer.videos`,
    
    `useofeachplatform.facebook.watch.influencer.videos` =
      `useofeachplatform.facebook.watch.inflencer.videos`,
    
    `useofeachplatform.youtube.watch.influencer.videos` =
      `useofeachplatform.youtube.watch.inflencer.videos`,
    
    `useofeachplatform.dstv.watch.influencer.videos` =
      `useofeachplatform.dstv.watch.inflencer.videos`,
    
    `useofeachplatform.smart.tvwatch.influencer.videos` =
      `useofeachplatform.smart.tvwatch.inflencer.videos`,
    
    `useofeachplatform.other.specify.watch.influencer.videos` =
      `useofeachplatform.other.specify.watch.inflencer.videos`)


### Drop considerationset.none

curr_month_renamed$`considerationset.none` <- NULL 
curr_month_renamed$q072.inv.trial.prod.none.of.the.above <- NULL

curr_month1 <- curr_month_renamed

colnames(select(curr_month1,contains("equityattributes")))

colnames(select(old,contains("equityattributes")))

colnames(select(curr_month1,contains("equityattributes")))

old$base <- NULL

#Create data frame with both colnames
var_names <- data.table(old = colnames(old), Current = colnames(curr_month1))


#Write csv then edit the names to match using vlookup
write.csv(var_names,"../Working/var_names.csv")


#read changed names
read_names <- read.xlsx("../Working/var_names.xlsx", sheet = "var_names")


colnames(curr_month1) <- read_names[[3]][!is.na(read_names[[3]])]
colnames(old) <- read_names[[2]][!is.na(read_names[[2]])]


# curr_month$youngestchildage <- as.character(curr_month$youngestchildage)
# 
# curr_month$youngestchildweight <- as.character(curr_month$youngestchildweight)

p2m <- curr_month1

master <- bind_rows(old,p2m)

### Using previous names ordering to align the current names ordering
previous_names <- colnames(old)
previous_names <- data.frame(previous_names)
previous_names <- previous_names %>% dplyr::mutate(id = row_number())

write.csv(previous_names,"../Working/previous_colnames_ordering.csv")


write.csv(colnames(master),"../Working/master.csv")


read_master <- read.xlsx("../Working/master.xlsx", sheet = "master")

master1 <- master[,c( read_master[[1]])]

#When there are no additional brands added to spontaneous brand and ad run the below
#master1 <- master

#colnames(master1)[colnames(master1) %>% str_detect("^spontaneousbrandawareness")] %>% str_replace_all("spontaneousbrandawareness.","") -> x

#Incase RTools is missing in path and openxslx:write.xlsx is not working use the below code to run it temporarily on the current R Session. This means if you close R the session settings is lost.
#Sys.setenv("R_ZIPCMD" = "C:/Rtools/bin/zip.exe")


########Working on Total awareness----

master1$unaidedbrandawareness.tom <- master1$unaidedbrandawareness.tom %>% str_replace_all(c("Cuddlers"="cuddlers","Huggies"="huggies","Lovies"="lovies","Pampers"="pampers","Cuddles"="cuddles","Clicks"="clicks","Comfort"="comfort","None"="none","Panda"="panda","Johnson's"="johnsons","johnson's"="johnsons","Tiny Tots"="tinytots","Tiny tots"="tinytots","Baby Steps"="baby.steps"))

unique(master1$unaidedbrandawareness.tom)

# master1$spontaneousbrandawareness.cuddles[is.na(master1$spontaneousbrandawareness.cuddles)] <- master1$spontaneousbrandawareness.cuddles[is.na(master1$spontaneousbrandawareness.cuddles)]

# master1$spontaneousbrandawareness.cuddles <- NULL

#tot_var <- data.table::data.table(tot = colnames(select(master1, contains("totalspontaneousbrandaw"))))
spont_var <- data.table::data.table(spont = colnames(select(master1, starts_with("spontaneousbrandaw"))))
master1$unaidedbrandawareness.tom[is.na(master1$unaidedbrandawareness.tom)] <- "none"
tom_brand <- data.table::data.table(tom = unique(master1$unaidedbrandawareness.tom))

#tot_var$brand <- str_replace_all(tot_var$tot,"totalspontaneousbrandawareness.","") %>% str_to_lower() %>% str_replace_all("\\|\\s|[:punct:]","")
spont_var$brand <- str_replace_all(spont_var$spont,"spontaneousbrandawareness.","") %>% str_to_lower() %>% str_replace_all("\\.|\\s|[:punct:]","")
tom_brand$brand <- str_replace_all(tom_brand$tom,"spontaneousbrandawareness.","") %>% str_to_lower() %>% str_replace_all("\\s|\\.|[:punct:]","")

var_x <- full_join(tom_brand,spont_var, by = "brand")
dup_varname <- var_x[var_x$brand %in% var_x$brand[duplicated(var_x$brand)],] %>% arrange(brand)
dup_varname

##Correct variables with duplicated brand names and different TOM brand names or spontaneous brand names

master2 <- master1

#var_x <- full_join(var_x,tom_brand, by = "brand")

var_x$tom[!is.na(var_x$tom)]

var_x$tot <- case_when(!is.na(var_x$spont) ~ paste("total",var_x$spont,sep = ""),
                       is.na(var_x$spont) ~ str_c("totalspontaneousbrandawareness.",var_x$tom %>% str_to_lower() %>% str_replace_all("[:punct:]","") %>% str_replace_all(" ",".")))
var_x
#table(master1$totalspontaneousbrandadawareness.alltyme)

master2 <- select(master2, -starts_with("totalspontaneousbrand"))
colnames(master2)

master3 <- master2

for(i in seq_along(var_x$tot)){
  if(!is.na(var_x$tom[i])){master3[[var_x$tot[i]]] <- case_when(master3[["unaidedbrandawareness.tom"]] == var_x$tom[i] ~ "Yes")
}
  #if(!is.na(var_x$spont[i])){master3[[var_x$tot[i]]] <- case_when(master3[[var_x$spont[i]]] == "Yes" ~ "Yes")}
  if(!is.na(var_x$spont[i])){master3[[var_x$tot[i]]][master3[[var_x$spont[i]]] == "Yes"] <- "Yes"
}
}

tot_aware <- colnames(select(master3, starts_with("totalspontaneousbrandawareness.")))
tot_aware

for(j in seq_along(tot_aware)){
  master3[[tot_aware[j]]][((master3$month_year %in% names(table(master3$month_year[master3[[tot_aware[j]]] == "Yes"]))) & is.na(master3[[tot_aware[j]]]))] <- "No"
}


########Working on Total AD awareness----

master4 <- master3

master4$unaidedbrandadawareness.tom[is.na(master4$unaidedbrandadawareness.tom)] <- "None"

master4$unaidedbrandadawareness.tom <- master4$unaidedbrandadawareness.tom %>% str_replace_all(c("Cuddlers"="cuddlers","Clicks"="clicks","Huggies"="huggies","None"="none","Pampers"="pampers","Lovies"="lovies","Cuddles"="cuddles","Lovie's"="lovies","Comfort"="comfort","Johnson's"="johnsons","johnson's"="johnsons","Tiny Tots"="tinytots","Tiny tots"="tinytots"))

#tot_var <- data.table::data.table(tot = colnames(select(master1, contains("totalspontaneousbrandaw"))))
spont_var <- data.table::data.table(spont = colnames(select(master4, starts_with("spontaneousbrandadaw"))))

tom_brand <- data.table::data.table(tom = unique(master4$unaidedbrandadawareness.tom))
tom_brand <- tom_brand[!is.na(tom_brand$tom)]

#tot_var$brand <- str_replace_all(tot_var$tot,"totalspontaneousbrandawareness.","") %>% str_to_lower() %>% str_replace_all("\\|\\s|[:punct:]","")
spont_var$brand <- str_replace_all(spont_var$spont,"spontaneousbrandadawareness.","") %>% str_to_lower() %>% str_replace_all("\\.|\\s|[:punct:]","")
tom_brand$brand <- str_replace_all(tom_brand$tom,"spontaneousbrandadawareness.","") %>% str_to_lower() %>% str_replace_all("\\s|\\.|[:punct:]","")

var_x <- full_join(tom_brand,spont_var, by = "brand")
dup_varname <- var_x[var_x$brand %in% var_x$brand[duplicated(var_x$brand)],] %>% arrange(brand)
dup_varname
##Correct variables with duplicated brand names and different TOM brand names or spontaneous brand names

master5 <- master4

#var_x <- full_join(var_x,tom_brand, by = "brand")

var_x$tom[!is.na(var_x$tom)]

var_x$tot <- case_when(!is.na(var_x$spont) ~ paste("total",var_x$spont,sep = ""),
                       is.na(var_x$spont) ~ str_c("totalspontaneousbrandadawareness.",var_x$tom %>% str_to_lower() %>% str_replace_all("[:punct:]","") %>% str_replace_all(" ",".")))
var_x
#table(master1$totalspontaneousbrandadawareness.alltyme)

master5 <- select(master5, -starts_with("totalspontaneousbrandad"))
# colnames(master5)

master6 <- master5

for(i in seq_along(var_x$tot)){
  if(!is.na(var_x$tom[i])){master6[[var_x$tot[i]]] <- case_when(master6[["unaidedbrandadawareness.tom"]] == var_x$tom[i] ~ "Yes")
  }
  #if(!is.na(var_x$spont[i])){master3[[var_x$tot[i]]] <- case_when(master3[[var_x$spont[i]]] == "Yes" ~ "Yes")}
  if(!is.na(var_x$spont[i])){master6[[var_x$tot[i]]][master6[[var_x$spont[i]]] == "Yes"] <- "Yes"
}
}
tot_aware <- colnames(select(master6, starts_with("totalspontaneousbrandadawareness.")))
tot_aware

for(j in seq_along(tot_aware)){
  master6[[tot_aware[j]]][((master6$month_year %in% names(table(master6$month_year[master6[[tot_aware[j]]] == "Yes"]))) & is.na(master6[[tot_aware[j]]]))] <- "No"
}

writexl::write_xlsx(master6,"../Working/Geopoll_P&G_SA_Babycare_Aug2021_Feb2026.xlsx")

