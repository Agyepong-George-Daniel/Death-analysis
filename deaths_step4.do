**************Overalldeaths_without_ICDcodes dataset***********
clear
cls
  ******Importing Data******
import excel "Produced Datasets\deaths_v2.xlsx", sheet("Sheet1") firstrow
br
drop A
br if regexm( ICD11_CauseofdeathAimmediat, "[ ][aA][sS][sS][oO][cC][iI][aA][tT][eE][dD][ ]" )
replace ICD11_CauseofdeathAimmediat = regexr( ICD11_CauseofdeathAimmediat , "[ ][aA][sS][sS][oO][cC][iI][aA][tT][eE][dD][ ].*", "")
br if regexm( ICD11_CauseofdeathAimmediat, "[ ][aA][sS][sS][oO][cC][iI][aA][tT][eE][dD][ ]" )
br if regexm( ICD11_CauseofdeathAimmediat, "[ ][dD][uU][eE][ ][tT][oO][ ]" )
replace ICD11_CauseofdeathAimmediat = regexr( ICD11_CauseofdeathAimmediat , "[ ][dD][uU][eE][ ][tT][oO][ ].*", "")
br if regexm( ICD11_CauseofdeathAimmediat, "[ ][dD][uU][eE][ ][tT][oO][ ]" )
br if regexm( ICD11_CauseofdeathAimmediat, "[ ][wW][iI][tT][hH][ ]" )
replace ICD11_CauseofdeathAimmediat = regexr( ICD11_CauseofdeathAimmediat , "[ ][wW][iI][tT][hH][ ].*", "")
br if regexm( ICD11_CauseofdeathAimmediat, "[ ][wW][iI][tT][hH][ ]" )
br if regexm( ICD11_CauseofdeathAimmediat, "[ ][wW][iI][tT][hH][oO][uU][tT][ ]" )
replace ICD11_CauseofdeathAimmediat = regexr( ICD11_CauseofdeathAimmediat , "[ ][wW][iI][tT][hH][oO][uU][tT][ ].*", "")
br if regexm( ICD11_CauseofdeathAimmediat, "[ ][wW][iI][tT][hH][oO][uU][tT][ ]" )
br if regexm( ICD11_CauseofdeathAimmediat, "[ ][rR][eE][sS][uU][lL][tT]" )
replace ICD11_CauseofdeathAimmediat = regexr( ICD11_CauseofdeathAimmediat , "[ ][rR][eE][sS][uU][lL][tT].*", "")
br if regexm( ICD11_CauseofdeathAimmediat, "[ ][rR][eE][sS][uU][lL][tT]" )
br if regexm( ICD11_CauseofdeathAimmediat, "[ ][oO][rR][ ]" )
replace ICD11_CauseofdeathAimmediat = regexr( ICD11_CauseofdeathAimmediat , "[ ][oO][rR][ ].*", "")
br if regexm( ICD11_CauseofdeathAimmediat, "[ ][oO][rR][ ]" )
br if regexm( ICD11_CauseofdeathAimmediat, "[hH][uU][mM][aA][nN][ ]*[iI][mM][mM][uU][nN][oO][dD][eE][fF][iI][cC][iI][eE][nN][cC][yY][ ]*[vV][iI][rR][uU][sS]" )
replace ICD11_CauseofdeathAimmediat = regexr( ICD11_CauseofdeathAimmediat , "[hH][uU][mM][aA][nN][ ]*[iI][mM][mM][uU][nN][oO][ ]*[dD][eE][fF][iI][cC][iI][eE][nN][cC][yY][ ]*[vV][iI][rR][uU][sS]", " HIV ")
br if regexm( ICD11_CauseofdeathAimmediat, "[hH][uU][mM][aA][nN][ ]*[iI][mM][mM][uU][nN][oO][ ]*[dD][eE][fF][iI][cC][iI][eE][nN][cC][yY][ ]*[vV][iI][rR][uU][sS]" )
br if regexm( ICD11_CauseofdeathAimmediat, "[hH][iI][vV]" )
br if regexm( ICD11_CauseofdeathAimmediat, "[aA][cC][qQ][uU][iI][rR][eE][dD]" )
replace ICD11_CauseofdeathAimmediat = regexr( ICD11_CauseofdeathAimmediat , "[aA][cC][qQ][uU][iI][rR][eE][dD][ ]*[iI][mM][mM][uU][nN][oO][dD][eE][fF][iI][cC][iI][eE][nN][cC][yY][ ]*[sS][yY][nN][dD][rR][oO][mM][eE]", " HIV ")
replace ICD11_CauseofdeathAimmediat = regexr( ICD11_CauseofdeathAimmediat , "[aA][cC][qQ][uU][iI][rR][eE][dD][ ]*[iI][mM][mM][uU][nN][oO][dD][eE][fF][iI][cC][iI][eE][nN][cC][yY][ ]*", " HIV ")
replace ICD11_CauseofdeathAimmediat = regexr( ICD11_CauseofdeathAimmediat , "[aA][cC][qQ][uU][iI][rR][eE][dD][ ]*[iI][mM][mM][uU][nN][oO][dD][eE][fF][iI][cC][iI][eE][nN][cC][iI][eE][sS][ ]*", " HIV ")
br if regexm( ICD11_CauseofdeathAimmediat, "[aA][cC][qQ][uU][iI][rR][eE][dD]" )
br if regexm( ICD11_CauseofdeathAimmediat, "[aA][iI][dD][sS]" )
replace ICD11_CauseofdeathAimmediat =" HIV " if regexm( ICD11_CauseofdeathAimmediat, "[aA][iI][dD][sS]" )
br if regexm( ICD11_CauseofdeathAimmediat, "[aA][iI][dD][sS]" )
replace ICD11_CauseofdeathAimmediat = regexr( ICD11_CauseofdeathAimmediat , "-[ ][mM][uU][lL][tT][iI][pP][lL][eE]", " ")
replace ICD11_CauseofdeathAimmediat = regexr( ICD11_CauseofdeathAimmediat , "[sS][eE][xX][uU][aA][lL][lL][yY][ ]*[tT][rR][aA][nN][sS][mM][iI][tT][tT][eE][dD][ ]*[iI][nN][fF][eE][cC][tT][iI][oO][nN][sS]", " STDs ")
replace ICD11_CauseofdeathAimmediat = regexr( ICD11_CauseofdeathAimmediat , "[iI][sS][cC][hH][aA][eE][mM][iI][cC][ ]*[hH][eE][aA][rR][tT][ ]*[dD][iI][sS][eE][aA][sS][eE]", "ischaemicheartdisease")
replace ICD11_CauseofdeathAimmediat = regexr( ICD11_CauseofdeathAimmediat , "[hH][uU][mM][aA][nN][ ]*[iI][mM][mM][uU][nN][eE][ ]*[sS][eE][rR][uU][mM]", "humanimmuneserum")
replace ICD11_CauseofdeathAimmediat = regexr( ICD11_CauseofdeathAimmediat , "[iI][sS][cC][hH][aA][eE][mM][iI][cC][ ]*[mM][iI]", "ischaemicmi")
replace ICD11_CauseofdeathAimmediat = regexr( ICD11_CauseofdeathAimmediat , "[iI][sS][cC][hH][aA][eE][mM][iI][cC][ ]*[cC][oO][nN][gG][eE][sS][tT][iI][vV][eE][ ]*[hH][eE][aA][rR][tT][ ]*[fF][aA][iI][lL][uU][rR][eE]", "ischaemiccongestiveheartfailure")

export excel using "Produced Datasets\deaths_v3.xlsx", firstrow(variables) replace
