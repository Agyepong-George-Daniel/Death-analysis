clear
cls
  ******Importing Data******
import excel "Produced Datasets\deaths_v4.xlsx", sheet("Sheet1") firstrow
drop A

generate newgrpings="others"
sort grouped_causes
replace newgrpings = "ischaemic heart disease" if regexm( grouped_causes , "ischaemic heart disease")
replace newgrpings = "covid19" if regexm( grouped_causes , "covid19")
replace newgrpings = "stroke" if regexm(grouped_causes, "stroke")
replace newgrpings = "pulmonary disease" if regexm(grouped_causes, "pulmonary disease")
replace newgrpings = "respiratory disease" if regexm(grouped_causes, "respiratory disease")
replace newgrpings = "cancer" if regexm(grouped_causes, "cancer")
replace newgrpings = "alzheimer's disease" if regexm(grouped_causes, "alzheimer's disease")
replace newgrpings = "dementia" if regexm(grouped_causes, "dementia")
replace newgrpings = "diabetes" if regexm(grouped_causes, "diabetes")
replace newgrpings = "kidney disease or failure" if regexm(grouped_causes, "kidney disease or failure")
replace newgrpings = "tuberculosis" if regexm(grouped_causes, "tuberculosis")

generate anothergrpings="others"
replace anothergrpings = "respiratory disease" if regexm(grouped_causes, "respiratory disease")
replace anothergrpings = "pneumonia" if regexm(grouped_causes, "pneumonia")
replace anothergrpings = "sepsis" if regexm(grouped_causes, "sepsis")
replace anothergrpings = "accident" if regexm(grouped_causes, "accident")
replace anothergrpings = "stroke" if regexm(grouped_causes, "stroke")
replace anothergrpings = "septic shock" if regexm(grouped_causes, "septic shock")
replace anothergrpings = "pulmonary disease" if regexm(grouped_causes, "pulmonary disease")
replace anothergrpings = "anaemia" if regexm(grouped_causes, "anaemia")
replace anothergrpings = "hypertension" if regexm(grouped_causes, "hypertension")

generate newoldcauses="others"
replace newoldcauses = "respiratory disease" if regexm(grouped_causes, "respiratory disease")
replace newoldcauses = "pneumonia" if regexm(grouped_causes, "pneumonia")
replace newoldcauses = "sepsis" if regexm(grouped_causes, "sepsis")
replace newoldcauses = "accident" if regexm(grouped_causes, "accident")
replace newoldcauses = "septic shock" if regexm(grouped_causes, "septic shock")
replace newoldcauses = "anaemia" if regexm(grouped_causes, "anaemia")
replace newoldcauses = "hypertension" if regexm(grouped_causes, "hypertension")
replace newoldcauses = "ischaemic heart disease" if regexm( grouped_causes , "ischaemic heart disease")
replace newoldcauses = "covid19" if regexm( grouped_causes , "covid19")
replace newoldcauses = "stroke" if regexm(grouped_causes, "stroke")
replace newoldcauses = "pulmonary disease" if regexm(grouped_causes, "pulmonary disease")
replace newoldcauses = "cancer" if regexm(grouped_causes, "cancer")
replace newoldcauses = "alzheimer's disease" if regexm(grouped_causes, "alzheimer's disease")
replace newoldcauses = "dementia" if regexm(grouped_causes, "dementia")
replace newoldcauses = "diabetes" if regexm(grouped_causes, "diabetes")
replace newoldcauses = "kidney disease or failure" if regexm(grouped_causes, "kidney disease or failure")
replace newoldcauses = "tuberculosis" if regexm(grouped_causes, "tuberculosis")

 ******Encoding of string columns******
*****String columns exclude from encoding*******
*No string column was excluded
encode Organisationunitname, generate(unitname)
drop Organisationunitname
order unitname, before( Organisationunitnamehierarchy )
encode Organisationunitnamehierarchy, generate(unithierarchy)
drop Organisationunitnamehierarchy
order unithierarchy, before( Eventstatus )
encode Eventstatus, generate(eventstatus)
drop Eventstatus
order eventstatus, before( Occupation )
encode Occupation, generate(occupation)
drop Occupation
encode ICD11_CauseofdeathAimmediat, generate(ICD11_immediate)
drop ICD11_CauseofdeathAimmediat
order ICD11_immediate, before( Sex )
encode Sex, generate(sex)
drop Sex
order sex, before( GENAgeinyears )
encode GENAgeinyears, generate(age)
drop GENAgeinyears
order age, before(Region)
encode Region, generate(region)
drop Region
order region, after(unithierarchy)
recode Day (0 = 0 "Monday")(1 = 1 "Tuesday")(2 =2 "Wednesday")(3 =3 "Thursday")(4 = 4 "Friday")(5 = 5 "Saturday")(6 =6 "Sunday"), generate (day)
drop Day
recode Month (1=1 "January")(2=2 "Febuary")(3=3 "March")(4=4 "April")(5=5 "May")(6=6 "June")(7=7 "July")(8=8 "August")(9=9 "September")(10=10 "October")(11=11 "November")(12=12 "December"), generate (month)
drop Month
encode grouped_causes, generate(n_grouped_causes)
drop grouped_causes
order n_grouped_causes, after( ICD11_immediate )
encode newgrpings, generate(n_newgrpings)
drop newgrpings
order n_newgrpings, after( n_grouped_causes )
encode anothergrpings, generate(n_anothergrpings)
drop anothergrpings
order n_anothergrpings, after( n_grouped_causes )
encode newoldcauses, generate(n_newoldcauses)
drop newoldcauses
order n_newoldcauses, after( n_anothergrpings )
recode n_newgrpings (1 2 3 4 5 6 7 9 10 11 12 = 1 "Current killing diseases")(8 = 0 "others"), generate(disease_cat)
replace disease_cat = 2 if n_anothergrpings != 4 & n_newgrpings == 8
label define disease_cat 0"others" 1"Current killing diseases" 2"new killing diseases", modify
label values disease_cat disease_cat disease_cat
browse
describe
replace sex= 3 if sex==.


******Saving Of Dataset******
export excel using "Produced Datasets\deaths_v5.xlsx", firstrow(variables) replace

cls
codebook
****Descriptives*****
cls
summarize
foreach var in sex age occupation region month eventstatus n_newgrpings n_anothergrpings{
tab `var' Year, missing
}

tab n_newgrpings Year if n_newgrpings != 8, cell
tab n_anothergrpings Year if n_anothergrpings != 4, cell
bysort disease_cat : tab n_newoldcauses Year if n_anothergrpings != 11, col

foreach var in region occupation sex age{
tab `var' n_newoldcauses if n_newoldcauses!=11, chi row
}






cls

asdoc, text(Descriptives statistics) fs(12) font(Times New Roman) save(UHASwork_deaths data_new.doc)

asdoc, text(Table 4.1 below contains information on descriptive statistics.) append fs(12)

asdoc tab Year, nocf

foreach var in sex age occupation region month eventstatus n_newgrpings n_newoldcauses{
asdoc tab `var' Year, col nofreq missing title(Table 4.1: Descriptive statistics) fhc(\b) fs(12) font(Times New Roman) append label
}

foreach var in sex age occupation region month eventstatus n_newgrpings n_newoldcauses{
asdoc tab `var' Year, missing title(Table 4.1: Descriptive statistics) fhc(\b) fs(12) font(Times New Roman) append label
}

asdoc, text(Graphs) fs(12) font(Times New Roman) append
asdoc tab n_newgrpings Year if n_newgrpings != 8,  label append
asdoc tab n_newoldcauses Year if n_newoldcauses != 11,  label append