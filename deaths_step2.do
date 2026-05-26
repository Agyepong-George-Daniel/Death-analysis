**************2019 dataset***********
clear
cls
******Importing Dataset******
import excel "Produced Datasets\Uhas 2024 new-copy.xlsx", sheet("2019") firstrow
browse
describe
drop A
 ******Renaming Columns******
rename CauseofdeathAimmediate ICD11_CauseofdeathAimmediat
browse
describe
******Creation Of New Variables******
generate UnderlyingcauseofdeathICD = ""
browse
describe
******Saving Of Dataset******
save "Produced Datasets\2019dataset.dta", replace







**************2020 dataset***********
clear
cls
******Importing Dataset******
import excel "Produced Datasets\Uhas 2024 new-copy.xlsx", sheet("2020") firstrow
browse
describe
drop A
 ******Renaming Columns******
rename CauseofdeathAimmediate ICD11_CauseofdeathAimmediat
browse
describe
******Creation Of New Variables******
generate UnderlyingcauseofdeathICD = ""
browse
describe
******Saving Of Dataset******
save "Produced Datasets\2020dataset.dta", replace







**************2021 dataset***********
cls
clear
   ******Importing Data******
import excel "Produced Datasets\Uhas 2024 new-copy.xlsx", sheet("2021") firstrow
browse
describe
drop A
 ******Renaming Columns******
rename CauseofdeathAimmediate ICD11_CauseofdeathAimmediat
browse
describe
******Creation Of New Variables******
generate UnderlyingcauseofdeathICD = ""
browse
describe
******Saving Of Dataset******
save "Produced Datasets\2021dataset.dta", replace







**************2022 dataset***********
cls
clear
   ******Importing Data******
import excel "Produced Datasets\Uhas 2024 new-copy.xlsx", sheet("2022") firstrow
browse
describe
drop A
******Saving Of Dataset******
save "Produced Datasets\2022dataset.dta", replace







**************2023 dataset***********
cls
clear
   ******Importing Data******
import excel "Produced Datasets\Uhas 2024 new-copy.xlsx", sheet("2023") firstrow
browse
describe
drop A
******Saving Of Dataset******
save "Produced Datasets\2023dataset.dta", replace







**************Overall dataset***********
cls
append using "Produced Datasets\2019dataset.dta" "Produced Datasets\2020dataset.dta" "Produced Datasets\2021dataset.dta" "Produced Datasets\2022dataset.dta"
browse
describe
 ******Data Cleaning******
  *****Creation Of Region Variable***********
gen Region = "Oti" if regexm( Organisationunitnamehierarchy, "/[ ]*[oO][tT][iI][ ]*/" )
browse if Region ==""
replace Region = "Greater Accra" if regexm( Organisationunitnamehierarchy, "/[ ]*[gG][rR][eE][aA][tT][eE][rR][ ]*[aA][cC][cC][rR][aA][ ]*/" )
replace Region = "Eastern" if regexm( Organisationunitnamehierarchy, "/[ ]*[eE][aA][sS][tT][eE][rR][nN][ ]*/" )
replace Region = "Ashanti" if regexm( Organisationunitnamehierarchy, "/[ ]*[aA][sS][hH][aA][nN][tT][iI][ ]*/|/[ ]*[aA][sS][aA][nN][tT][iI][ ]*/" )
replace Region = "Volta" if regexm( Organisationunitnamehierarchy, "/[ ]*[vV][oO][lL][tT][aA][ ]*/" )
replace Region = "Western" if regexm( Organisationunitnamehierarchy, "/[ ]*[wW][eE][sS][tT][eE][rR][nN][ ]*/" )
replace Region = "Upper East" if regexm( Organisationunitnamehierarchy, "/[ ]*[uU][pP][pP][eE][rR][ ]*[eE][aA][sS][tT][ ]*/" )
replace Region = "Northern" if regexm( Organisationunitnamehierarchy, "/[ ]*[nN][oO][rR][tT][hH][eE][rR][nN][ ]*/" )
replace Region = "Brong Ahafo" if regexm( Organisationunitnamehierarchy, "/[ ]*[bB][rR][oO][nN][gG][ ]*[aA][hH][aA][fF][oO][ ]*/" )
replace Region = "Bono" if regexm( Organisationunitnamehierarchy, "/[ ]*[bB][oO][nN][oO][ ]*/" )
replace Region = "Central" if regexm( Organisationunitnamehierarchy, "/[ ]*[cC][eE][nN][tT][rR][aA][lL][ ]*/" )
replace Region = "Upper West" if regexm( Organisationunitnamehierarchy, "/[ ]*[uU][pP][pP][eE][rR][ ]*[wW][eE][sS][tT][ ]*/|/[ ]*[uU][pP][pP][eE][rR][ ]*[wW][eE][sS][tT][ ]*[rR][eE][gG][iI][oO][nN][ ]*/" )
replace Region = "Bono East" if regexm( Organisationunitnamehierarchy, "/[ ]*[bB][oO][nN][oO][ ]*[Ee][aA][sS][tT][ ]*/|/[ ]*[bB][oO][nN][oO][ ]*[rR][eE][gG][iI][oO][nN][ ]*/" )
replace Region = "North East" if regexm( Organisationunitnamehierarchy, "/[ ]*[nN][oO][rR][tT][hH][ ]*[Ee][aA][sS][tT][ ]*/|/[ ]*[nN][oO][rR][tT][hH][ ]*[Ee][aA][sS][tT][ ]*/[ ]*[rR][eE][gG][iI][oO][nN][ ]*/" )
replace Region = "Ahafo" if regexm( Organisationunitnamehierarchy, "/[ ]*[aA][hH][aA][fF][oO][ ]*/|/[ ]*[aA][hH][aA][fF][oO][ ]*[rR][eE][gG][iI][oO][nN][ ]*/" )
replace Region = "Savannah" if regexm( Organisationunitnamehierarchy, "/[ ]*[sS][aA][vV][aA][nN][nN][aA][hH][ ]*/|/[ ]*[sS][aA][vV][aA][nN][nN][aA][hH][ ]*[rR][eE][gG][iI][oO][nN][ ]*/" )
replace Region = "Western North" if regexm( Organisationunitnamehierarchy, "/[ ]*[wW][eE][sS][tT][eE][rR][nN][ ]*[nN][oO][rR][tT][hH][ ]*/|/[ ]*[wW][eE][sS][tT][eE][rR][nN][ ]*[nN][oO][rR][tT][hH][ ]*[rR][eE][gG][iI][oO][nN][ ]*/" )
replace Region = "Unknown" if Region == ""
******Handling Missing Values******
replace ICD11_CauseofdeathAimmediat = UnderlyingcauseofdeathICD if ICD11_CauseofdeathAimmediat==""
drop UnderlyingcauseofdeathICD
*****Removing Parts Of ICD Codes That Are Not Needed***********
sort ICD11_CauseofdeathAimmediat
browse
replace ICD11_CauseofdeathAimmediat = regexr( ICD11_CauseofdeathAimmediat , "\|INT[0-9][0-9][0-9][0-9][0-9]", "")
replace ICD11_CauseofdeathAimmediat = regexr( ICD11_CauseofdeathAimmediat , "INT[0-9][0-9][0-9][0-9][0-9]", "")
replace ICD11_CauseofdeathAimmediat = regexr( ICD11_CauseofdeathAimmediat , "[A-Z]*[0-9]+[A-Z]*\-*[A-Z]*[0-9]*[A-Z]*\|", "")
******Exporting Dataset to Excel*********
export excel using "Produced Datasets\deaths_v1.xlsx", firstrow(variables) replace
clear
cls
