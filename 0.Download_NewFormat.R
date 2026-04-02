rm(list = ls())

library(httr)
library(stringr)


file_path <- "/OneDrive - GeoPoll/Account Management - Ops/P&G/25-26 FY/South Africa/P&G SA Baby Care BHT FY 25-26/Data/Internal"



if (file.exists("~/../Geopoll Dropbox")) {
  setwd(paste0("~/..", file_path))
} else if (file.exists("E:/Geopoll Dropbox")) {
  setwd(paste0("E:", file_path))
} else if (file.exists(paste0(Sys.getenv("HomePath")))) {
  setwd(paste0(Sys.getenv("HomePath"), file_path))
} else {
  stop("None of the specified directories exist.")
}




d <-format(Sys.Date(), "%Y%m%d")

prep_date <-Sys.Date() + 1

start_date <- "2025-01-01"

org_prep_date <- start_date


#baseurl<-"http://de-ssas-3.mobileaccord.local/ReportServer/Pages/ReportViewer.aspx?/DE+-+Reports/Raw+Data+(research)/Client+Raw+Detail+v6_NoProc_Debug&PollId="


baseurl<-"http://de-ssas-3.mobileaccord.local:5333/report/csv?"

#pollId=14792508&startDate=2022-06-01&endDate=2022-12-01&reportId=0


# pollid<-c("20413508") 
# list_country <- c("Nigeria")
# list_mode <- c("MW")
# survey_state <- 1
# #survey_state <- c(1:4)

pollid<-c("21312239") 
list_country <- c("South Africa")
list_mode <- c("MW")
survey_state <- c(1,3)
#survey_state <- c(1:4)



#& lubridate::ymd(prep_date) <= "2023-03-08"
#& lubridate::ymd(prep_date) <= "2023-03-20" 

    for(i in seq_along(pollid)){
      
      for(j in seq_along(survey_state)){

    # pulling data Matched Conjoint Allstate ----------------------------------------------------
        
        #pollId=14792508&startDate=2022-06-01&endDate=2022-12-01&reportId=0
    
    #secondaryurl<-"&Unmatched=Matched+Only&StartDate="
    #secondaryurl<-"&Unmatched=Include+Unmatched&StartDate="
    startdate<-start_date
    edates<-"&EndDate="
    end_date= prep_date
    lasturi<-"pollId="
    #lasturi<-paste0("&SurveyState=",j,"&rs:Command=Render&rs:ClearSession=true&rs:Format=EXCELOPENXML")
    
    #Client Raw Detail v6_NoProc_Debug_3_States_
    
    if(TRUE){
    
    url<-paste(baseurl,lasturi,pollid[i],"&startDate=",lubridate::ymd(startdate) + 1,"&endDate=",end_date,"&reportId=",survey_state[j],sep="")
    
    file_name <- paste("../Raw/ResultDataOutput_",pollid[i],"_",list_country[i],"_",list_mode[i],"_",survey_state[j],"_",str_replace_all(lubridate::ymd(startdate) + 1,"-",""),"_",str_replace_all(lubridate::ymd(end_date) - 1,"-",""),".csv",sep="")
    
    
    startdownloadtime <- Sys.time()
    
    GET(url,authenticate(":", ":", "ntlm"),write_disk(file_name,overwrite = T))
    
    enddownloadtime <- Sys.time()
    
    write(c(as.character(startdownloadtime), as.character(enddownloadtime)),
          paste0("TimeTaken_",pollid[i],"_",format(Sys.Date(),"%Y%m%d"),".txt"))
    
    
    #download.file(url, file_name, method = 'auto')
    
    #curl::curl_download(url, "ResultDataOutput_19621508_India_MaitraA_CATI_0_20231218_20240216.csv")
    
    
    #http://de-ssas-3.mobileaccord.local:5333/report/csv?pollId=19621508&startDate=2023-12-19&endDate=2024-02-16&reportId=0

    
    
    }

    # LOI per Question
    if(FALSE){
      
    url_2 <-paste(baseurl_3,pollid[i],secondaryurl,lubridate::ymd(startdate) + 1,edates,end_date,lasturi,sep="")
    
    file_name_2 <- paste("../Raw/LOIperQuestion/QuestionTimes_per_QuestionV2_",pollid[i],"_",list_country[i],"_",list_mode[i],"_",survey_state[j],"_",str_replace_all(lubridate::ymd(startdate) + 1,"-",""),"_",str_replace_all(lubridate::ymd(end_date) - 1,"-",""),".xlsx",sep="")
    
    GET(url_2,authenticate(":", ":", "ntlm"),write_disk(file_name_2,overwrite = T))
    
    }
    
    
      } 
}


 
