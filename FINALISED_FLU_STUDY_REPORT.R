# =============================================================================
# SOUTH WEST FLU FEASIBILITY STUDY
# Complete three-year import, QA, charts, tables and PowerPoint production
# =============================================================================

# ----------------------------- OPTIONS ---------------------------------------
include_all_three_years <- TRUE
files <- c(
  `2023/24` = "SW Flu Feasibility Study v3 - Feb 24.xlsx",
  `2024/25` = "SW Flu Feasibility Study v1 - 25-03 MAR.xlsm",
  `2025/26` = "SW Flu Feasibility Study 25-26 v4 - inc Conditions - 26-03 Mar (002).xlsm"
)
output_dir <- "flu_outputs_corrected"
dir.create(output_dir, showWarnings=FALSE, recursive=TRUE)

# ----------------------------- PACKAGES --------------------------------------
packages <- c("readxl","dplyr","tidyr","purrr","stringr","readr","tibble",
              "ggplot2","scales","officer","flextable")
missing <- packages[!vapply(packages, requireNamespace, logical(1), quietly=TRUE)]
if (length(missing)) stop("Install missing packages first:\ninstall.packages(c(",
                          paste(sprintf('"%s"',missing),collapse=", "),"))")
invisible(lapply(packages,library,character.only=TRUE))
missing_files <- unname(files)[!file.exists(unname(files))]
if (length(missing_files)) stop("Missing workbook(s):\n",paste(missing_files,collapse="\n"))

# ----------------------------- DEFINITIONS -----------------------------------
south_west_sites <- c(
  "HMP Ashfield","HMP Bristol","HMP Channings Wood","HMP Dartmoor",
  "HMP Erlestoke","HMP Exeter","HMP Guys Marsh","HMP Leyhill",
  "HMP The Verne","HMP/YOI Eastwood Park","HMYOI Portland"
)
site_order <- c(south_west_sites,"Overall")
site_map <- c(
  "Ashfield"="HMP Ashfield","HMP Ashfield"="HMP Ashfield",
  "Bristol"="HMP Bristol","HMP Bristol"="HMP Bristol",
  "ChanningsWood"="HMP Channings Wood","Channings Wood"="HMP Channings Wood","HMP Channings Wood"="HMP Channings Wood",
  "Dartmoor"="HMP Dartmoor","HMP Dartmoor"="HMP Dartmoor",
  "Erlestoke"="HMP Erlestoke","HMP Erlestoke"="HMP Erlestoke",
  "Exeter"="HMP Exeter","HMP Exeter"="HMP Exeter",
  "GuysMarsh"="HMP Guys Marsh","Guys Marsh"="HMP Guys Marsh","HMP Guys Marsh"="HMP Guys Marsh",
  "Leyhill"="HMP Leyhill","HMP Leyhill"="HMP Leyhill",
  "TheVerne"="HMP The Verne","The Verne"="HMP The Verne","HMP The Verne"="HMP The Verne",
  "EastwoodPark"="HMP/YOI Eastwood Park","Eastwood Park"="HMP/YOI Eastwood Park","HMP/YOI Eastwood Park"="HMP/YOI Eastwood Park",
  "Portland"="HMYOI Portland","HMYOI Portland"="HMYOI Portland"
)
group_levels <- c("Overall","65+ Group","Clinical Risk Group","Flu Feasibility Group (18-64)")
prison_type_map <- c(
  "HMP Ashfield"="C MCOSO","HMP Bristol"="B","HMP Channings Wood"="C",
  "HMP Dartmoor"="C (national resource)","HMP Erlestoke"="C (national resource)",
  "HMP Exeter"="C","HMP Guys Marsh"="C","HMP Leyhill"="D",
  "HMP The Verne"="C MCOSO","HMP/YOI Eastwood Park"="Female","HMYOI Portland"="C YOI"
)
reference_2023_24 <- tribble(
  ~site,~pilot_n,~crg_n,~age65_n,~pilot_d,~crg_d,~age65_d,
  "HMP Ashfield",16,71,78,315,107,96,
  "HMP Bristol",38,53,21,1445,365,50,
  "HMP Channings Wood",43,124,56,866,252,73,
  "HMP Dartmoor",18,112,97,491,181,126,
  "HMP Erlestoke",3,27,7,574,152,13,
  "HMP Exeter",13,45,11,930,193,27,
  "HMP Guys Marsh",34,36,6,646,167,11,
  "HMP Leyhill",13,76,68,421,168,89,
  "HMP The Verne",25,110,118,393,174,152,
  "HMP/YOI Eastwood Park",147,132,7,568,238,10,
  "HMYOI Portland",20,81,1,795,190,3,
  "Overall",370,867,470,7444,2187,650
)
ltc_fields <- c("Asplenia or Spleen Dysfunction","BMI >=40","Chronic Heart Disease",
                "Chronic Kidney Disease","Chronic Liver Disease",
                "Chronic Neurological Disease or Learning Disability",
                "Chronic Respiratory Disease or Asthma","Diabetes or Adrenal Insufficiency",
                "Immunosuppressed","Stroke or TIA","Other Risk")
as_num <- function(x) suppressWarnings(as.numeric(as.character(x)))
as_flag <- function(x) replace_na(as_num(x),0)
standard_site <- function(x,fallback=NA_character_) {
  x <- str_squish(as.character(x)); x[is.na(x)|x==""] <- fallback
  y <- unname(site_map[x]); if_else(!is.na(y),y,x)
}
wilson_ci <- function(x,n,z=qnorm(.975)) {
  valid <- !is.na(x)&!is.na(n)&n>0&x>=0&x<=n
  p <- centre <- half <- rep(NA_real_,length(x)); p[valid] <- x[valid]/n[valid]
  centre[valid] <- (p[valid]+z^2/(2*n[valid]))/(1+z^2/n[valid])
  half[valid] <- z*sqrt(p[valid]*(1-p[valid])/n[valid]+z^2/(4*n[valid]^2))/(1+z^2/n[valid])
  tibble(ci_low=if_else(valid,pmax(0,centre-half),NA_real_),
         ci_high=if_else(valid,pmin(1,centre+half),NA_real_))
}
round_half_up <- function(x,digits=1) floor(x*10^digits+0.5)/10^digits

# ----------------------------- 2023/24 ---------------------------------------
import_2023_24 <- function(file) {
  lookup <- tribble(
    ~group,~prior_sheet,~here_sheet,~declined_sheet,~total_sheet,
    "Flu Feasibility Group (18-64)","1","2","3","4",
    "Clinical Risk Group","5","6","7","8",
    "65+ Group","9","10","11","12"
  )
  read_measure <- function(sheet,value_name) {
    d <- read_excel(file,sheet=sheet,skip=4,.name_repair="unique_quiet")
    if (!all(c("Organisation Name","Patient Count")%in%names(d))) stop("Expected columns absent on 2023/24 sheet ",sheet)
    region_col <- names(d)[str_detect(names(d),regex("^Site / Region$|^Region$",ignore_case=TRUE))][1]
    if (!is.na(region_col)) d <- d %>% filter(is.na(.data[[region_col]])|
      str_detect(as.character(.data[[region_col]]),regex("South West",ignore_case=TRUE)))
    d %>% transmute(site=standard_site(.data[["Organisation Name"]]),value=as_flag(.data[["Patient Count"]])) %>%
      filter(site%in%south_west_sites) %>% group_by(site) %>%
      summarise(value=sum(value,na.rm=TRUE),.groups="drop") %>% rename(!!value_name:=value)
  }
  pmap_dfr(lookup,function(group,prior_sheet,here_sheet,declined_sheet,total_sheet) {
    read_measure(prior_sheet,"prior") %>% full_join(read_measure(here_sheet,"here"),by="site") %>%
      full_join(read_measure(declined_sheet,"declined"),by="site") %>%
      full_join(read_measure(total_sheet,"total"),by="site") %>%
      mutate(season="2023/24",group=group,
             across(c(prior,here,declined,total),~replace_na(.x,0)),.before=1)
  })
}

# ----------------------------- 2024/25 ---------------------------------------
import_2024_25 <- function(file) {
  sheets <- setdiff(excel_sheets(file),c("Summary","VStack","Lists","DynamicList"))
  map_dfr(sheets,function(sh) {
    d <- read_excel(file,sheet=sh,skip=2,.name_repair="unique_quiet") %>% filter(!if_all(everything(),is.na))
    nms <- names(d)
    pick <- function(pattern) {z <- nms[str_detect(nms,regex(pattern,ignore_case=TRUE))][1];
      if(is.na(z)) stop("Could not find '",pattern,"' in 2024/25 sheet ",sh); z}
    org <- pick("Organisation Name")
    specs <- tribble(
      ~group,~prior_p,~here_p,~declined_p,~total_p,
      "Flu Feasibility Group (18-64)","^01 [|].*Not In Clinical Risk Group","^02 [|].*Not In Clinical Risk Group","^03 [|].*Not In Clinical Risk Group","^04 [|].*Not In Clinical Risk Group",
      "Clinical Risk Group","^05 [|].*In Clinical Risk Group","^06 [|].*In Clinical Risk Group","^07 [|].*In Clinical Risk Group","^08 [|].*In Clinical Risk Group",
      "65+ Group","^09 [|].*65yo[+]","^10 [|].*65yo[+]","^11 [|].*65yo[+]","^12 [|].*65yo[+]"
    )
    pmap_dfr(specs,function(group,prior_p,here_p,declined_p,total_p) {
      tibble(season="2024/25",site=standard_site(d[[org]],sh),group=group,
             prior=as_flag(d[[pick(prior_p)]]),here=as_flag(d[[pick(here_p)]]),
             declined=as_flag(d[[pick(declined_p)]]),total=as_flag(d[[pick(total_p)]])) %>%
        filter(site%in%south_west_sites)
    })
  })
}

# ----------------------------- 2025/26 ---------------------------------------
import_2025_26 <- function(file) {
  d <- read_excel(file,sheet="VStack",skip=3,.name_repair="unique_quiet") %>% filter(!if_all(everything(),is.na))
  required <- c("Organisation Name","Group","Vaccinated Prior to Arrival","Vaccinated Here",
                "Declined Vaccination Here","Total Population","Length","Site / Region")
  absent <- setdiff(required,names(d)); if(length(absent)) stop("Missing 2025/26 VStack columns: ",paste(absent,collapse=", "))
  d %>% filter(str_detect(as.character(.data[["Site / Region"]]),regex("^South West$",ignore_case=TRUE))) %>%
    transmute(season="2025/26",site=standard_site(.data[["Organisation Name"]]),
      group=case_when(.data[["Group"]]=="Clinical Risk Group"~"Clinical Risk Group",
                      .data[["Group"]]=="65+"~"65+ Group",
                      .data[["Group"]]=="Flu Feasibility"~"Flu Feasibility Group (18-64)",TRUE~NA_character_),
      duration=as.character(.data[["Length"]]),prior=as_flag(.data[["Vaccinated Prior to Arrival"]]),
      here=as_flag(.data[["Vaccinated Here"]]),declined=as_flag(.data[["Declined Vaccination Here"]]),
      total=as_flag(.data[["Total Population"]]),across(any_of(ltc_fields),as_flag)) %>%
    filter(site%in%south_west_sites,!is.na(group))
}

# ----------------------------- IMPORT / COUNTS -------------------------------
d23 <- import_2023_24(files[["2023/24"]]); d24 <- import_2024_25(files[["2024/25"]]); d25 <- import_2025_26(files[["2025/26"]])
all_groups <- bind_rows(d23,d24,d25)
by_group <- all_groups %>% group_by(season,site,group) %>%
  summarise(vaccinated_prior=sum(prior),vaccinated_here=sum(here),declined=sum(declined),
            total_population=sum(total),.groups="drop")
overall <- by_group %>% group_by(season,site) %>%
  summarise(group="Overall",vaccinated_prior=sum(vaccinated_prior),vaccinated_here=sum(vaccinated_here),
            declined=sum(declined),total_population=sum(total_population),.groups="drop")
site_counts <- bind_rows(by_group,overall)
region_counts <- site_counts %>% filter(group!="Overall") %>% group_by(season,group) %>%
  summarise(site="Overall",vaccinated_prior=sum(vaccinated_prior),vaccinated_here=sum(vaccinated_here),
            declined=sum(declined),total_population=sum(total_population),.groups="drop")
region_overall <- region_counts %>% group_by(season) %>%
  summarise(site="Overall",group="Overall",vaccinated_prior=sum(vaccinated_prior),
            vaccinated_here=sum(vaccinated_here),declined=sum(declined),
            total_population=sum(total_population),.groups="drop")
base_counts <- bind_rows(site_counts,region_counts,region_overall)

results <- bind_rows(
  base_counts %>% mutate(measure="Vaccinated here among those still eligible",numerator=vaccinated_here,
                         denominator=total_population-vaccinated_prior,
                         denominator_rule="Vaccinated in prison / (Total population minus vaccinated prior to arrival)"),
  base_counts %>% mutate(measure="Total recorded vaccination coverage",numerator=vaccinated_here+vaccinated_prior,
                         denominator=total_population,
                         denominator_rule="Vaccinated (includes vaccinated prior to arrival) / total population")
) %>% mutate(proportion=if_else(denominator>0,numerator/denominator,NA_real_)) %>%
  bind_cols(wilson_ci(.$numerator,.$denominator)) %>%
  mutate(percentage=100*proportion,result=sprintf("%.1f%% (%s/%s)",percentage,comma(numerator),comma(denominator)),
         site=factor(site,levels=site_order),group=factor(group,levels=group_levels),
         season=factor(season,levels=names(files)),
         measure=factor(measure,levels=c("Vaccinated here among those still eligible","Total recorded vaccination coverage"))) %>%
  arrange(measure,group,site,season)
write_csv(results,file.path(output_dir,"all_chart_data_long.csv"))
invalid <- results %>% filter(!is.na(proportion)&(proportion<0|proportion>1|numerator>denominator|denominator<=0))
if(nrow(invalid)){write_csv(invalid,file.path(output_dir,"STOP_impossible_values.csv"));stop("Impossible values detected")}

# ---------------------- 2023/24 REFERENCE QA ---------------------------------
qa_2023_long <- results %>% filter(as.character(season)=="2023/24",as.character(measure)=="Total recorded vaccination coverage") %>%
  mutate(group=as.character(group),site=as.character(site)) %>% select(site,group,numerator,denominator,percentage)
qa_2023_wide <- qa_2023_long %>% filter(site!="Overall",group!="Overall") %>%
  mutate(code=case_when(group=="Flu Feasibility Group (18-64)"~"pilot",group=="Clinical Risk Group"~"crg",group=="65+ Group"~"age65")) %>%
  select(site,code,numerator,denominator,percentage) %>%
  pivot_wider(names_from=code,values_from=c(numerator,denominator,percentage),names_glue="{code}_{.value}")
qa_2023_overall <- qa_2023_long %>% filter(site=="Overall",group!="Overall") %>%
  mutate(code=case_when(group=="Flu Feasibility Group (18-64)"~"pilot",group=="Clinical Risk Group"~"crg",group=="65+ Group"~"age65")) %>%
  select(code,numerator,denominator,percentage) %>%
  pivot_wider(names_from=code,values_from=c(numerator,denominator,percentage),names_glue="{code}_{.value}") %>%
  mutate(site="Overall",.before=1)
qa_2023_compare <- reference_2023_24 %>% left_join(bind_rows(qa_2023_wide,qa_2023_overall)%>%distinct(site,.keep_all=TRUE),by="site") %>%
  mutate(pilot_match=pilot_n==pilot_numerator&pilot_d==pilot_denominator,
         crg_match=crg_n==crg_numerator&crg_d==crg_denominator,
         age65_match=age65_n==age65_numerator&age65_d==age65_denominator,
         exact_match=pilot_match&crg_match&age65_match)
write_csv(qa_2023_compare,file.path(output_dir,"qa_2023_24_against_report_table.csv"))
if(any(!qa_2023_compare$exact_match,na.rm=TRUE)||any(is.na(qa_2023_compare$exact_match))) stop("2023/24 QA mismatch")
report_table_2023 <- qa_2023_compare %>% transmute(
  Location=site,`Category / prison type`=if_else(site=="Overall","",unname(prison_type_map[site])),
  `Numerator 18-64`=pilot_n,`Numerator 18-64 Eligible`=crg_n,`Numerator 65+ Eligible`=age65_n,
  `Denominator 18-64`=pilot_d,`Denominator 18-64 Eligible`=crg_d,`Denominator 65+ Eligible`=age65_d,
  `Uptake 18-64`=sprintf("%.1f%%",round_half_up(100*pilot_n/pilot_d)),
  `Uptake 18-64 Eligible`=sprintf("%.1f%%",round_half_up(100*crg_n/crg_d)),
  `Uptake 65+ Eligible`=sprintf("%.1f%%",round_half_up(100*age65_n/age65_d)))
write_csv(report_table_2023,file.path(output_dir,"table_2023_24_exact_consistency_check.csv"))

# ----------------------------- DURATION / LTC --------------------------------
duration_levels <- c("1-14 days","15-28 days","29 + days","Overall")
d25_duration <- d25 %>% filter(total==1) %>% mutate(duration=str_squish(duration),duration=case_when(
  str_detect(duration,"^1.?14")~"1-14 days",str_detect(duration,"^15.?28")~"15-28 days",
  str_detect(duration,"^29")~"29 + days",TRUE~NA_character_))
make_duration_counts <- function(label){z<-if(label=="Overall") d25_duration else filter(d25_duration,duration==label);
  z%>%group_by(group)%>%summarise(vaccinated_prior=sum(prior),vaccinated_here=sum(here),total_population=n(),.groups="drop")%>%mutate(duration=label)}
duration_counts <- map_dfr(duration_levels,make_duration_counts)
duration_long <- bind_rows(
  duration_counts%>%mutate(measure="Vaccinated here among those still eligible",numerator=vaccinated_here,denominator=total_population-vaccinated_prior),
  duration_counts%>%mutate(measure="Total recorded vaccination coverage",numerator=vaccinated_here+vaccinated_prior,denominator=total_population)) %>%
  mutate(percentage=100*numerator/denominator,result=sprintf("%.1f%% (%s/%s)",percentage,comma(numerator),comma(denominator)))
make_duration_table <- function(m) duration_long%>%filter(measure==m)%>%
  mutate(group=recode(group,"65+ Group"="Over 65 years old","Clinical Risk Group"="18–65 years at risk","Flu Feasibility Group (18-64)"="Pilot group"))%>%
  select(duration,group,result)%>%pivot_wider(names_from=group,values_from=result)%>%complete(duration=duration_levels)%>%
  mutate(duration=factor(duration,levels=duration_levels))%>%arrange(duration)%>%rename(`Duration of prison stay`=duration)
duration_table_coverage <- make_duration_table("Total recorded vaccination coverage")

ltc_source <- d25 %>% filter(group%in%c("Clinical Risk Group","65+ Group"),total==1)
ltc_type_by_group <- ltc_source %>%
  pivot_longer(all_of(ltc_fields),names_to="condition",values_to="flag") %>%
  filter(flag==1) %>%
  group_by(group,condition) %>%
  summarise(vaccinated_prior=sum(prior),vaccinated_here=sum(here),
            total_population=n(),.groups="drop")
ltc_type_overall <- ltc_type_by_group %>%
  group_by(condition) %>%
  summarise(vaccinated_prior=sum(vaccinated_prior),
            vaccinated_here=sum(vaccinated_here),
            total_population=sum(total_population),.groups="drop") %>%
  mutate(group="Overall",.before=1)
ltc_type_counts <- bind_rows(ltc_type_by_group,ltc_type_overall)

ltc_count_by_group <- ltc_source %>%
  mutate(n_ltc=rowSums(across(all_of(ltc_fields)),na.rm=TRUE),
         ltc_count=if_else(n_ltc>=5,"5+",as.character(n_ltc))) %>%
  group_by(group,ltc_count) %>%
  summarise(vaccinated_prior=sum(prior),vaccinated_here=sum(here),
            total_population=n(),.groups="drop")
ltc_count_overall <- ltc_count_by_group %>%
  group_by(ltc_count) %>%
  summarise(vaccinated_prior=sum(vaccinated_prior),
            vaccinated_here=sum(vaccinated_here),
            total_population=sum(total_population),.groups="drop") %>%
  mutate(group="Overall",.before=1)
ltc_count_counts <- bind_rows(ltc_count_by_group,ltc_count_overall)
make_two_measures <- function(x) bind_rows(
  x%>%mutate(measure="Vaccinated here among those still eligible",numerator=vaccinated_here,denominator=total_population-vaccinated_prior),
  x%>%mutate(measure="Total recorded vaccination coverage",numerator=vaccinated_here+vaccinated_prior,denominator=total_population)) %>%
  mutate(proportion=numerator/denominator)%>%bind_cols(wilson_ci(.$numerator,.$denominator))%>%
  mutate(percentage=100*proportion,result=sprintf("%.1f%% (%s/%s)",percentage,numerator,denominator))
ltc_type <- make_two_measures(ltc_type_counts); ltc_count <- make_two_measures(ltc_count_counts)
write_csv(ltc_type,file.path(output_dir,"ltc_by_condition_both_definitions.csv"))
write_csv(ltc_count,file.path(output_dir,"ltc_by_number_both_definitions.csv"))

# ----------------------------- CHARTS ----------------------------------------
years_to_plot <- if(include_all_three_years) names(files) else c(names(files)[1],tail(names(files),1))
palette <- c("2023/24"="#4472C4","2024/25"="#70AD47","2025/26"="#C0504D")
chart_title <- function(g) recode(as.character(g),"Overall"="Vaccination Uptake: Overall","65+ Group"="Vaccination Uptake: 65+ Group",
  "Clinical Risk Group"="Vaccination Uptake: Clinical Risk Group","Flu Feasibility Group (18-64)"="Vaccination Uptake: Flu Feasibility Group (18-64)")
make_chart <- function(g,m){z<-results%>%filter(group==g,measure==m,as.character(season)%in%years_to_plot,!is.na(site))%>%
  mutate(site=factor(as.character(site),levels=rev(site_order))); coverage<-!str_detect(as.character(m),regex("still eligible",ignore_case=TRUE));
  sub<-if(coverage)"Source: Oxleas NHS Foundation Trust" else "Vaccinated in prison / (Total population minus vaccinated prior to arrival)";
  ggplot(z,aes(site,proportion,fill=season))+geom_col(position=position_dodge(.82),width=.72)+
  geom_text(aes(label=percent(proportion,accuracy=.1)),position=position_dodge(.82),hjust=-.08,size=2.5)+coord_flip(clip="off")+
  scale_fill_manual(values=palette,drop=FALSE)+scale_y_continuous(labels=percent_format(),limits=c(0,min(1,max(z$proportion)*1.18)))+
  labs(title=chart_title(g),subtitle=sub,x=NULL,y=NULL,fill=NULL)+theme_minimal(base_size=9)+theme(
  plot.title=element_text(size=7,face="bold",colour="black"),plot.subtitle=element_text(size=6.5,colour="black"),
  axis.text.y=element_text(size=7.5),axis.text.x=element_text(size=7),legend.position="bottom",legend.text=element_text(size=8),panel.grid.major.y=element_blank())}
coverage_measure <- levels(results$measure)[!str_detect(levels(results$measure),regex("still eligible",ignore_case=TRUE))][1]
eligible_measure <- levels(results$measure)[str_detect(levels(results$measure),regex("still eligible",ignore_case=TRUE))][1]
coverage_grid <- tibble(group=group_levels,measure=coverage_measure)%>%mutate(chart=map2(group,measure,make_chart))
eligible_grid <- tibble(group=group_levels,measure=eligible_measure)%>%mutate(chart=map2(group,measure,make_chart))

status_data <- bind_rows(region_counts%>%mutate(group=as.character(group)),region_overall%>%mutate(group=as.character(group))) %>%
  mutate(prior_pct=vaccinated_prior/total_population,here_pct=vaccinated_here/total_population,
         declined_pct=declined/total_population,other_pct=pmax(0,1-prior_pct-here_pct-declined_pct),
         group=factor(group,levels=group_levels),season=factor(season,levels=names(files)))%>%
  filter(as.character(season)%in%years_to_plot)%>%select(season,group,`Not recorded vaccinated or declined`=other_pct,
  Declined=declined_pct,`Vaccinated here`=here_pct,`Vaccinated before arrival`=prior_pct)%>%
  pivot_longer(-c(season,group),names_to="status",values_to="share")%>%mutate(status=factor(status,
  levels=c("Not recorded vaccinated or declined","Declined","Vaccinated here","Vaccinated before arrival")))
write_csv(status_data,file.path(output_dir,"vaccination_status_by_year_group.csv"))

# Table of the exact figures used in the 100% stacked vaccination-status chart.
# Each cell shows numerator / denominator (percentage).
status_table <- bind_rows(
  region_counts %>% mutate(group=as.character(group)),
  region_overall %>% mutate(group=as.character(group))
) %>%
  filter(season %in% years_to_plot) %>%
  mutate(
    not_recorded=pmax(0,total_population-vaccinated_prior-vaccinated_here-declined),
    `Vaccinated before arrival`=sprintf("%s / %s (%.1f%%)",
      comma(vaccinated_prior),comma(total_population),100*vaccinated_prior/total_population),
    `Vaccinated here`=sprintf("%s / %s (%.1f%%)",
      comma(vaccinated_here),comma(total_population),100*vaccinated_here/total_population),
    Declined=sprintf("%s / %s (%.1f%%)",
      comma(declined),comma(total_population),100*declined/total_population),
    `Not recorded vaccinated or declined`=sprintf("%s / %s (%.1f%%)",
      comma(not_recorded),comma(total_population),100*not_recorded/total_population),
    Group=factor(group,levels=group_levels),
    Season=factor(season,levels=years_to_plot)
  ) %>%
  arrange(Group,Season) %>%
  select(Group,Season,`Vaccinated before arrival`,`Vaccinated here`,Declined,
         `Not recorded vaccinated or declined`)
write_csv(status_table,file.path(output_dir,"vaccination_status_chart_table.csv"))
p_status <- ggplot(status_data,aes(season,share,fill=status))+geom_col(width=.68)+
  geom_text(data=status_data%>%filter(status!="Not recorded vaccinated or declined"),
            aes(label=if_else(share>=.025,percent(share,accuracy=.1),"")),position=position_stack(vjust=.5),colour="white",fontface="bold",size=2.6)+
  facet_wrap(~group,ncol=2,drop=FALSE)+scale_fill_manual(values=c("Not recorded vaccinated or declined"="#D9E2F3","Declined"="#A5A5A5",
  "Vaccinated here"="#70AD47","Vaccinated before arrival"="#2F5597"),drop=FALSE)+scale_y_continuous(labels=percent_format(),limits=c(0,1),expand=c(0,0))+
  labs(title="Vaccination status by season and eligibility group",subtitle="Source: Oxleas NHS Foundation Trust",x=NULL,y=NULL,fill=NULL)+theme_minimal(base_size=9)+
  theme(plot.title=element_text(size=7,face="bold",colour="black"),plot.subtitle=element_text(size=6.5,colour="black"),
  strip.text=element_text(size=8,face="bold"),legend.position="bottom",legend.text=element_text(size=7))

make_ltc_type_chart <- function(m){z<-ltc_type%>%filter(measure==m)%>%mutate(group=recode(group,"Clinical Risk Group"="18–65 at risk",
                              "65+ Group"="65+","Overall"="Overall"),
         group=factor(group,levels=c("18–65 at risk","65+","Overall")));
  ggplot(z,aes(reorder(condition,proportion),proportion,fill=group))+geom_col(position=position_dodge(.78),width=.68)+
  geom_text(aes(label=percent(proportion,accuracy=.1)),position=position_dodge(.78),hjust=-.08,size=2.5)+coord_flip(clip="off")+
  scale_y_continuous(labels=percent_format(),limits=c(0,min(1,max(z$proportion)*1.2)))+
  scale_fill_manual(values=c("18–65 at risk"="#4472C4","65+"="#C0504D","Overall"="#70AD47"),drop=FALSE)+
  labs(title="2025/26 Vaccination uptake by long term condition",subtitle="Source: Oxleas NHS Foundation Trust",x=NULL,y=NULL,fill=NULL)+theme_minimal(base_size=9)+
  theme(plot.title=element_text(size=7,face="bold",colour="black"),plot.subtitle=element_text(size=6.5,colour="black"),legend.position="bottom",axis.text.y=element_text(size=6.7))}
make_ltc_count_chart <- function(m){z<-ltc_count%>%filter(measure==m)%>%mutate(group=recode(group,"Clinical Risk Group"="18–65 at risk",
                              "65+ Group"="65+","Overall"="Overall"),
         group=factor(group,levels=c("18–65 at risk","65+","Overall")));
  ggplot(z,aes(factor(ltc_count,levels=c("0","1","2","3","4","5+")),proportion,fill=group))+geom_col(position=position_dodge(.78),width=.68)+
  geom_text(aes(label=percent(proportion,accuracy=.1)),position=position_dodge(.78),vjust=-.25,size=2.5)+
  scale_y_continuous(labels=percent_format(),limits=c(0,min(1,max(z$proportion)*1.18)))+
  scale_fill_manual(values=c("18–65 at risk"="#4472C4","65+"="#C0504D","Overall"="#70AD47"),drop=FALSE)+
  labs(title="2025/26 Vaccination uptake by number of long term conditions",subtitle="Source: Oxleas NHS Foundation Trust",x="Number of LTCs",y=NULL,fill=NULL)+
  theme_minimal(base_size=9)+theme(plot.title=element_text(size=7,face="bold",colour="black"),plot.subtitle=element_text(size=6.5,colour="black"),legend.position="bottom")}

# ----------------------------- PNG EXPORT / PPT ------------------------------
img_dir <- file.path(output_dir,"powerpoint_chart_images_final");dir.create(img_dir,showWarnings=FALSE,recursive=TRUE)
safe <- function(x) str_replace_all(str_to_lower(x),"[^a-z0-9]+","_")
export_grid <- function(grid,prefix) grid%>%mutate(png=map2_chr(group,measure,function(g,m){f<-file.path(img_dir,paste0(prefix,"_",safe(g),".png"));
  ggsave(f,make_chart(g,m),width=8.30,height=6.60,units="in",dpi=220,bg="white");f}))
coverage_grid <- export_grid(coverage_grid,"coverage"); eligible_grid <- export_grid(eligible_grid,"eligible")
status_png <- file.path(img_dir,"vaccination_status.png");ggsave(status_png,p_status,width=8.23,height=6.50,units="in",dpi=220,bg="white")
ltc_type_png <- file.path(img_dir,"ltc_type_coverage.png");ggsave(ltc_type_png,make_ltc_type_chart(coverage_measure),width=8.13,height=6.45,units="in",dpi=220,bg="white")
ltc_count_png <- file.path(img_dir,"ltc_count_coverage.png");ggsave(ltc_count_png,make_ltc_count_chart(coverage_measure),width=8,height=6.35,units="in",dpi=220,bg="white")

ppt <- read_pptx();ppt <- add_slide(ppt,layout="Title Slide",master="Office Theme")%>%ph_with("South West Flu Feasibility Study",location=ph_location_type("ctrTitle"))%>%
  ph_with(paste("Vaccination uptake |",paste(years_to_plot,collapse=", ")),location=ph_location_type("subTitle"))
ft_2023 <- flextable(report_table_2023)%>%theme_vanilla()%>%bold(part="header")%>%bg(part="header",bg="#44546A")%>%color(part="header",color="white")%>%
  fontsize(size=6,part="all")%>%padding(padding=1.5,part="all")%>%align(align="center",part="all")%>%align(j=1:2,align="left",part="body")
ppt <- add_slide(ppt,layout="Blank",master="Office Theme")%>%ph_with("2023/24 consistency check: South West prisons",location=ph_location(left=.50,top=.15,width=9.00,height=.4),
  text_style=fp_text(font.size=10,bold=TRUE,color="black"))%>%ph_with(ft_2023,location=ph_location(left=.25,top=.68,width=9.50,height=6.45))
add_png_slide <- function(ppt,path,w,h,top=.38) {
  # Centre against the presentation's actual slide size. The default Office
  # theme may be 10 x 7.5 inches rather than 13.33 x 7.5 widescreen.
  sz <- slide_size(ppt)
  safe_w <- min(w, sz$width - 0.50)
  safe_h <- min(h, sz$height - top - 0.25)
  left <- (sz$width - safe_w) / 2
  add_slide(ppt,layout="Blank",master="Office Theme") %>%
    ph_with(
      external_img(path,width=safe_w,height=safe_h),
      location=ph_location(left=left,top=top,width=safe_w,height=safe_h)
    )
}
for(f in coverage_grid$png) ppt <- add_png_slide(ppt,f,8.30,6.60,.38)
ppt <- add_png_slide(ppt,status_png,8.23,6.50,.42)

# Figures feeding the 100% stacked vaccination-status chart.
ft_status <- flextable(status_table) %>%
  theme_vanilla() %>%
  bold(part="header") %>%
  bg(part="header",bg="#44546A") %>%
  color(part="header",color="white") %>%
  fontsize(size=7.2,part="all") %>%
  padding(padding=2,part="all") %>%
  align(align="center",part="all") %>%
  align(j=1,align="left",part="body") %>%
  width(j=1,width=1.65) %>%
  width(j=2,width=.72) %>%
  width(j=3:6,width=1.55)
ppt <- add_slide(ppt,layout="Blank",master="Office Theme") %>%
  ph_with("Figures used in vaccination-status chart",
          location=ph_location(left=.60,top=.22,width=8.80,height=.4),
          text_style=fp_text(font.size=10,bold=TRUE,color="black")) %>%
  ph_with("Cells show numerator / denominator (percentage). Source: Oxleas NHS Foundation Trust",
          location=ph_location(left=.60,top=.62,width=8.80,height=.3),
          text_style=fp_text(font.size=7,color="black")) %>%
  ph_with(ft_status,location=ph_location(left=.25,top=1.05,width=9.50,height=5.95))

ppt <- add_png_slide(ppt,ltc_type_png,8.13,6.45,.42)
ppt <- add_png_slide(ppt,ltc_count_png,8,6.35,.48)
ft_dur <- flextable(duration_table_coverage)%>%theme_vanilla()%>%bold(part="header")%>%bg(part="header",bg="#44546A")%>%color(part="header",color="white")%>%
  fontsize(size=9,part="all")%>%align(align="center",part="all")%>%autofit()
ppt <- add_slide(ppt,layout="Blank",master="Office Theme")%>%ph_with("Flu vaccine uptake 2025/26",location=ph_location(left=.85,top=.3,width=8.30,height=.45),
  text_style=fp_text(font.size=10,bold=TRUE,color="black"))%>%ph_with(ft_dur,location=ph_location(left=.55,top=1.15,width=8.90,height=3.7))%>%
  ph_with("Source: Oxleas NHS Foundation Trust",location=ph_location(left=.85,top=5.25,width=8.30,height=.4),text_style=fp_text(font.size=7,color="black"))
for(f in eligible_grid$png) ppt <- add_png_slide(ppt,f,8.30,6.60,.38)
pptx_file <- file.path(output_dir,"SW_flu_charts_final_report_order_v3.pptx");print(ppt,target=pptx_file)
write_csv(tibble(season=names(files),file=unname(files),included_in_charts=names(files)%in%years_to_plot),file.path(output_dir,"import_manifest.csv"))
message("Complete: ",normalizePath(pptx_file))
