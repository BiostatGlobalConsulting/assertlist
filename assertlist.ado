*! assertlist version 2.31 - Mary Kay Trimner & Dale Rhoda - 2026-12-28
*******************************************************************************
* Change log
* 				Updated
*				version
* Date 			number 	Name				What Changed
* 2017-10-20	2.00	Mary Kay Trimner	Redesign & implement based on v1
*											and ideas for improvement
* 2017-08-26	2.01	Dale Rhoda			Added 'list' option
* 2017-11-21	2.01	Mary Kay Trimner	Changed variable name from 
*											`assertion_that_failed' to
*											`assertion_syntax'
*											also changed Excel Column list to local
*											`exlist'
* 2018-03-21	2.02	MK Trimner			Rearranged
* 2018-04-10	2.03	MK Trimner			Corrected no-fix sheet to check for previous variables
*											Formatted date variables to export in date format
*											Checked var type for CHECKLIST FIX variables
*											if they were in date format, 
*											change corresponding var_# format to match.
* 2018-09-13	2.04	MK Trimner			Changed var type to show full type 
*											Adjusted local in replace statement to
*											pull first 3 characters from the full var type
* 2018-09-27	2.05	MK Trimner			Added sheet name to Summary tab note
* 2018-10-04	2.06	MK Trimner			Changed the str## in post file to reflect max length of 2045
*											Corrected typos
* 2018-11-06	2.07	MK Trimner			Use numtobase26() to pull the Excel column name we need
* 2018-11-21	2.08	MK Trimner			Remove Replace Statements and put in Replace program
*											to speed up the process
*											Made the width of replace column and variable type
*											0 so they are hidden from the spreadsheet
*											allowing the user to see the relevant data
* 2019-02-19	2.09	MK Trimner			Added excel formatting to use fmtid when v15
*											Kept original format for v14
*											Set global at start of program with version number	
* 2019-04-17	2.10	MK Trimner			Removed column for replace statement	
*											Removed all comments with replace and any 
*											noi di that were commented out to clean up program	
* 2019-04-26	2.11	MK Trimner			Added wrap text in version 14 excel formatting	
*											Removed code to format and hide replace variables since these were removed		
* 2020-03-20	2.12	MK Trimner			Cleaned up comments	
* 2020-04-09	2.13	MK Trimner			Made changes to pass through list option for FIX spreadsheets	
* 2020-04-09	2.14	Dale Rhoda 	        Added some space around assertlist warning msgs			
* 2020-04-29	2.15	MK Trimner			Added code to create sheetname with $SEQUENCE number if not provided
*											Added nolabel option for exporting during all for consistency	
* 2020-08-04	2.16	MK Trimner			Added check to make sure sheet name does not end in fix
*											cleaned up syntax to see if is an assertlist "fix" tab	
*											Added IDS option to export list of IDs to a tab (removed in 2.17)
* 2020-09-10	2.17	MK Trimner			Added idlist to nonfix excel option
*											and made other adjustments to accommodate this change
*											cleaned up error message that references keep to include list option
*											cleaned up comments on summary tab/screen
*											Removed comment to sheet_name in Assertlist_summary if all lines passed
*											Removed sections to export ids for all tabs as made a separate program
* 2021-03-31	2.18	MK Trimner			Added formatting option to prevent excel errors and speed up run
* 2021-09-02	2.19	MK Trimner			Removed SHEET message if all pass assertion
* 2022-03-16	2.20	MK Trimner			Switched the order of output to align with how user specified them
* 2022-03-29								Made it so that variable _al_obs_number is always part of IDLIST
*											to help identify failed assertions across dataset. This will not be put out in the summary tab IDLIST unless no other variables were specified in IDLIST 
* 2022-04-12	2.21	MK Trimner			Removed di of list from previous change debug process
* 2023-01-31	2.22	MK Trimner			changed from noFormat to just Format. This is more logical
*											Changed formatting to use formatids when
*											using stata version >=15 			
* 2024-03-20	2.23	MK Trimner			Updated the row value if sheet exists to remove blank rows	
* 2024-09-10			MK Trimner			Corrected row number for appending to existing sheet
*											Added SIMPLIFY option
* 2026-01-21	2.24	MK Trimner			Simplified Formatting
* 2026-12-22			Claude				Change log only, no change to the code. The entries listed here were
*											written by Claude from the Git history. The edits they describe were made
*											by MK Trimner on the dates shown:
*											2.16 (2020-08-04): the line about the IDS option
*											2024-09-10: the entry with no version number (commit b227c48)
* 2026-12-22	2.25	Claude for D Rhoda	Merged with MK Trimner's version 2.24, which was not in the BGC repository.
*											Not used from 2.24: the blank row between assertions on a sheet
*											Requires Stata 16 or later; removed the Stata 14 formatting code
*											Corrected the row used to add output to an existing sheet; since 2.23
*											the last row on an unformatted sheet was overwritten
*											Format option no longer formats a blank row below the data
*											Missing values in the assertion count as TRUE, as in assert
*											Exit if the assertion is text or a number other than 0 or 1
*											Exit if SHEET is Assertlist_Summary, in upper or lower case
*											Sheet names that differ only in case are treated as the same sheet
*											Exit if IDLIST includes a variable with a date or time format
*											Exit with a message if EXCEL has been through assertlist_cleanup
*											Restored the warning when IDLIST does not uniquely identify rows
*											Original values in FIX sheets keep their storage type, so are not rounded
*											Times, months, quarters etc. are written correctly
*											Variable names such as num no longer cause an error in FIX
*											No extra column when a CHECKLIST name is part of an IDLIST or LIST name
*											Corrected message when dataset already has _al_obs_number
*											A LIST name that begins another variable's name, such as hh and hhsize,
*											no longer puts values under the wrong name when output is added to a sheet
* 2026-12-22	2.26	Claude for D Rhoda	Removed the lines that began with capture program drop
*											A variable can be in both IDLIST and LIST, or listed twice, with FIX
*											Exit with a message, before anything is written, if SHEET has a character that
*											is not allowed or if the dataset has a variable name that assertlist creates
*											Column names are written without putexcel, so the user's own putexcel set is kept
*											Renamed the global SEQUENCE to AL_SEQ, so a user's global is not overwritten
*											Renamed the Mata object b to al_b, so a user's Mata object is not overwritten
*											Corrected typos. The message about FIX no longer says that IDLIST is required
* 2026-12-22	2.27	Claude for D Rhoda	Column names are written all at once. Version 2.26 was slow with many columns
*											FORMAT gives Excel's text format to the yellow cells of string variables, so 0005 stays 0005
*											The user can add columns to the right of the columns on a sheet, such as notes
*											FORMAT keeps dates that were already typed as corrections. They are written as text, such
*											as 06/Jan/2025, which assertlist_replace can read
* 2026-12-22	2.28	Claude for D Rhoda	If SHEET is not specified, check whether the default sheet, such as 2, already exists.
*											Before, the new results replaced a sheet with that name
*											Row numbers and totals are correct in datasets with more than 16,777,216 rows
*											Corrected a comment
* 2026-12-25	2.29	Claude for D Rhoda	FIX sheets have a new column, _al_review_OK_or_UNABLE, where a reviewer can record what they
*											found if no correction is needed. It is to the left of _al_var_1, so the columns for the
*											CHECKLIST variables are one column farther to the right than before. Change any .do file
*											that types corrections in these cells with putexcel. For example, J2 is now K2
*											Sheets made by an earlier version keep their columns when more output is added
* 2026-12-26	2.30	Claude for D Rhoda	A variable whose name only begins with _al_obs_number no longer stops the program
* 2026-12-28	2.31	Claude for D Rhoda	New option REVIEWED names earlier workbooks. A row that was marked OK or UNABLE there is not
*											listed again if the assertion, the IDs and the values are the same. The summary sheet has a new
*											column with the number of these rows, _al_number_reviewed, if REVIEWED is specified
*											Exit if the assertion uses returned results: r(), e() or s(). Before, it could list the wrong rows
*******************************************************************************
*
* Contact Dale Rhoda (Dale.Rhoda@biostatglobal.com) with comments & suggestions.
*
program assertlist
	version 16
	syntax anything(name=assertion equalok everything) [, KEEP(varlist) ///
	       LIST(varlist) IDlist(varlist) CHECKlist(varlist) TAG(string) ///
		   EXCEL(string asis) SHEET(string asis) FIX FORMAT SIMPLIFY REVIEWED(string asis)]
	
	* Assertions are about variables. The commands below change r(), e() and s() before the
	* assertion is evaluated, so the wrong rows could be listed
	mata: assertlist_returned(st_local("assertion"))
	if "`returned'" != "" {
		noi di as error "Assertlist error: ASSERTION cannot use returned results, such as `returned')."
		noi di as error "Save the value first and use what you saved, such as: local limit = r(mean)"
		noi di as error "See Limitations in help assertlist."
		noi di as error "Exiting program"
		exit 99
	}
	
	
	preserve
	
	* First save current file as a tempfile to be used later as 
	* We will be importing throughout the next few steps if excel file
	* Already exists
	qui {
		tempfile hold
		save "`hold'", replace
						
		 * This program will call several subprograms  
		 * The first will check all input options
		 noi check_options, keep(`keep') list(`list') ///
			   idlist(`idlist') checklist(`checklist') ///
			   excel(`excel') sheet(`sheet') `fix' hold(`hold') `ids'
		
		* If everything passes the check
		* use `hold' file and generate assertion
		use "`hold'", clear
		capture gen _al_asrt = `assertion' 
		
		* Create variables to hold user input data: 
		* Assertion syntax and Tag (Blank if not specified) 
		gen _al_assertion_syntax = `"`assertion'"'
		gen _al_tag = "`tag'"
			
		* Create variable that shows check sequence
		gen _al_check_sequence=$AL_SEQ
		
		* If it is an invalid assertion, exit the program
		if _rc!=0 {
			noi di as error "Assertlist error: Invalid ASSERTION: `assertion'"
			noi di as error "Issue may be due to syntax error or variable " ///
							"in assertion does not exist in dataset."
			noi di as error "Correct issue and rerun."
			noi di as error "Exiting program"
			noi di as text "`msg'"
			exit 99
		}
		
		* The assertion must give a number
		capture confirm numeric variable _al_asrt
		if _rc != 0 {
			noi di as error `"Assertlist error: ASSERTION gives text, not TRUE or FALSE: `assertion'"'
			noi di as error "Exiting program"
			exit 99
		}
		* Missing counts as TRUE, as it does in Stata's assert command.
		* Rows left out by IF or IN stay missing and are not counted.
		tempvar covered
		assertion_rows `assertion'
		gen byte `covered' = 1 `rowsif' `rowsin'
		replace _al_asrt = 1 if missing(_al_asrt) & `covered' == 1
		count if !inlist(_al_asrt, 0, 1) & `covered' == 1
		if r(N) > 0 {
			noi di as error `"Assertlist error: ASSERTION is a number other than TRUE (1) or FALSE (0) in `=r(N)' row(s): `assertion'"'
			noi di as error "Write it as a comparison, such as x == 1."
			noi di as error "Exiting program"
			exit 99
		}
		drop `covered'
		
		* Save changes to tempfile
		save "`hold'", replace
		
		* Find the rows that were reviewed earlier. _al_asrt is 2 for these rows
		if `"`reviewed'"' != "" {
			noi skip_reviewed, hold(`hold') idlist(`idlist') checklist(`checklist') reviewed(`reviewed')
			local passreviewed reviewed
			
			* With EXCEL, the program that writes the summary sheet shows this message
			count if _al_asrt == 2
			local num_reviewed = r(N)
			count if inlist(_al_asrt, 0, 2)
			if "`excel'" == "" & `num_reviewed' > 0 {
				reviewed_message `r(N)' `num_reviewed'
				noi di as text "`message'"
			}
		}
		
		* If EXCEL is specified write the excel summary
		* to show how many passed, failed and were included in assertion
		if "`excel'"!="" {
		    local passthroughoptions
		    if "`idlist'" != "" local passthroughoptions idlist(`idlist')
			if "`keep'" != "" local passthroughoptions `passthroughoptions' keep(`keep')
			if "`checklist'" != "" local passthroughoptions `passthroughoptions' checklist(`checklist')
			if "`sheetmessage'" != "" local passthroughoptions `passthroughoptions' sheetmsg(`sheetmessage')
			
			noi write_xl_summary, assertion(`assertion') excel(`excel') ///
			hold(`hold') summaryexists(`summaryexists') sheet(`sheet') `passthroughoptions' `format' `simplify' `passreviewed'
		}
		
		* If there were lines that failed the assertion, complete the below steps
		use "`hold'", clear
		summarize _al_asrt 
		if `=r(min)'== 0 {
		
			* Trim down dataset to the vars needed
			noi trimdown, keep(`varkeep') hold(`hold') idlist(`idlist')
			
			* If FIX is specified, create the fix page
			local fixpassthrough 
			if "`keep'"!="_al_obs_number" local fixpassthrough keep(`keep')
			if "`fix'"!=""	///
				noi write_fix_sheet, excel(`excel') sheet(`sheet') ///
				check(`checklist') id(`idlist') sheetexists(`sheetexists') ///
				hold(`hold') row(`row') num(`num') orgvarlist(`orgvarlist') `fixpassthrough' `format'
				
			* If EXCEL option is not specified, display results on screen
			if "`excel'"==""  {
			    
				local message 
				local header
				if "`idlist'" == "_al_obs_number" local message "Dataset row numbers that contradict the assertion:" 
				if "`keep'" == "" & "`idlist'" == "_al_obs_number" local header noheader
					noi di ""
					noi di "`message'"
					noi di as text "`msg'"
					noi list `varkeep', table noobs `header'
					*noi list `idlist' `keep', table noobs `header'
			}

			* If EXCEL is specified, but not FIX
			if "`excel'"!="" & "`fix'"=="" noi write_nofix_sheet, excel(`excel') ///
			sheet(`sheet') sheetexists(`sheetexists') row(`row') orgvarlist(`orgvarlist') `format'
			
		}
			
		* Bring back original dataset to Stata
		restore
	}
end	   
		
		
********************************************************************************
********************************************************************************
******				Find the IF and IN parts of the assertion			   *****
********************************************************************************
********************************************************************************

program assertion_rows

	syntax anything(equalok) [if] [in]
	c_local rowsif `"`if'"'
	c_local rowsin `in'

end

********************************************************************************
********************************************************************************
******			Message if rows are left out because of REVIEWED			 *****
********************************************************************************
********************************************************************************
* Puts the text in local `message' in the calling program. It is short, so it fits on one line of a log
program define reviewed_message

	args failed reviewed
	
	local s = cond(`failed' == 1, "", "s")
	local are = cond(`reviewed' == 1, "is", "are")
	c_local message "`failed' observation`s' failed the assertion; `reviewed' reviewed earlier `are' not listed."

end

********************************************************************************
********************************************************************************
******					Find rows that were reviewed earlier					 *****
********************************************************************************
********************************************************************************
* REVIEWED has the names of one or more workbooks. A row that failed is not listed again if a FIX
* sheet there has a row with OK or UNABLE, no correction, and the same assertion, IDs and values.
* The values are those of the CHECKLIST variables, and of the LIST variables that are in the assertion.
* If anything differs, or cannot be compared, the row is listed.
* Sets _al_asrt to 2 for the rows that are not listed

program define skip_reviewed

	syntax, HOLD(string asis) IDLIST(varlist) REVIEWED(string asis) [CHECKLIST(varlist)]
	
	qui {
		* Row numbers can change from one dataset to the next, so they cannot be used to find the row
		local obsvar _al_obs_number
		local ids : list idlist - obsvar
		if "`ids'" == "" {
			noi di as error "Assertlist error: You must specify the IDLIST option with the REVIEWED option."
			noi di as error "Exiting program"
			exit 99
		}
		
		* Check all of the files before anything is written
		local f 0
		gettoken file reviewed : reviewed
		while `"`file'"' != "" {
			if lower(substr(`"`file'"',-5,.)) == ".xlsx" local file = substr(`"`file'"',1,length(`"`file'"')-5)
			capture import excel using `"`file'.xlsx"', describe
			if _rc != 0 {
				noi di as error `"Assertlist error: The file in option REVIEWED does not exist or cannot be read: `file'.xlsx"'
				noi di as error "If the name of a file has spaces, put it in quotation marks."
				noi di as error "Exiting program"
				exit 99
			}
			local ++f
			local file`f' `"`file'"'
			local sheets`f' = r(N_worksheet)
			forvalues s = 1/`sheets`f'' {
				local sheet`f'_`s' `"`r(worksheet_`s')'"'
			}
			gettoken file reviewed : reviewed
		}
		
		* If two rows of the dataset have the same IDs, it is not certain which one was reviewed.
		* Excel stores no more than 16 digits of an ID
		use "`hold'", clear
		tempvar certain
		bysort `ids' (_al_obs_number): gen byte `certain' = _N == 1
		foreach v in `ids' {
			capture confirm numeric variable `v'
			if _rc == 0 replace `certain' = 0 if abs(`v') >= 1e16 & !missing(`v')
		}
		sort _al_obs_number
		count if _al_asrt == 0 & `certain' == 0
		if r(N) > 0 noi di as text "`r(N)' observation(s) that failed the assertion are listed even if they were reviewed earlier, because IDLIST does not identify them uniquely."
		
		tempname old now
		tempvar match
		tempfile book
		forvalues i = 1/`f' {
			local marked 0
			forvalues s = 1/`sheets`i'' {
				if lower(substr(`"`sheet`i'_`s''"',-4,.)) != "_fix" continue
				
				capture frame drop `old'
				frame create `old'
				local usable 0
				frame `old' {
					capture import excel using `"`file`i''.xlsx"', sheet(`"`sheet`i'_`s''"') firstrow clear allstring
					if _rc == 0 & c(k) > 0 {
						reviewed_names
						if "`oldids'" != "" local usable 1
					}
					
					* Keep the rows that were reviewed and have no correction
					if `usable' == 1 {
						keep if inlist(ustrupper(ustrtrim(_al_entry)),"OK","UNABLE")
						foreach v of varlist _al_correct_var_* {
							drop if ustrtrim(`v') != ""
						}
						local marked = `marked' + _N
						mata: assertlist_same_assertion("`hold'")
						if _N == 0 | !`: list ids === oldids' local usable 0
					}
				}
				if `usable' == 0 continue
				
				* Values to compare: the variables that were checked, and those in LIST that are
				* in the assertion or in CHECKLIST now
				local compare
				frame `old' {
					foreach v of varlist _al_var_* {
						levelsof `v', local(names) clean
						local compare `compare' `names'
					}
				}
				local listed
				foreach v in `oldlist' {
					if ustrregexm(_al_assertion_syntax[1],"\b`v'\b") | `: list v in checklist' local listed `listed' `v'
				}
				local compare `compare' `listed'
				local compare : list uniq compare
				
				* A variable that is not in the dataset now cannot be compared
				local numeric
				local found
				foreach v in `compare' {
					capture confirm variable `v', exact
					if _rc != 0 continue
					local found `found' `v'
					capture confirm numeric variable `v'
					local numeric `numeric' `=_rc == 0'
				}
				
				* Write the values of today to a workbook and read them again, so that they are
				* changed in the same way as those in the earlier workbook
				capture frame drop `now'
				frame put _al_obs_number `ids' `found' if _al_asrt == 0 & `certain' == 1, into(`now')
				frame `now': local rows = _N
				if `rows' == 0 continue
				frame `now' {
					times_to_text
					order _al_obs_number `ids'
					export excel using "`book'.xlsx", replace firstrow(var) nolabel datestring("%tdDD/Mon/CCYY")
					import excel using "`book'.xlsx", firstrow clear allstring
					gen byte `match' = 0
					mata: assertlist_find_reviewed("`old'", "`ids'", "`found'", "`numeric'", "`listed'", "`checklist'", "`match'")
					keep if `match'
				}
				mata: assertlist_mark_reviewed("`now'")
			}
			if `marked' == 0 noi di as text `"`file`i''.xlsx has no rows marked OK or UNABLE that can be used."'
		}
		capture erase "`book'.xlsx"
		foreach v in `old' `now' {
			capture frame drop `v'
		}
		drop `certain'
		save "`hold'", replace
	}
end

* Name the columns of a FIX sheet as assertlist did, also if it has been through assertlist_cleanup.
* Returns the ID variables in local OLDIDS, and the LIST variables in local OLDLIST.
* OLDIDS is empty if the sheet cannot be used

program define reviewed_names

	c_local oldids
	c_local oldlist
	local ids
	local list
	local part ids
	foreach v of varlist * {
		local label : variable label `v'
		local name
		if inlist("`label'","_al_check_sequence","Assertion Sequence Number") 				local name _al_check_sequence
		if inlist("`label'","_al_num_var_checked","Number of Variables Checked in Assertion") local name _al_num_var_checked
		if inlist("`label'","_al_obs_number","Observation Number in Dataset") 				local name _al_obs_number
		if inlist("`label'","_al_assertion_syntax","Assertion Syntax") 						local name _al_assertion_syntax
		if inlist("`label'","_al_tag","User Specified Additional Information") 				local name _al_tag
		if strpos("`label'","_al_review_") == 1 | strpos("`label'","If Not Corrected: ") == 1 	local name _al_entry
		if strpos("`label'","_al_correct_var_") == 1 											local name `label'
		if strpos("`label'","Blank Space for User ") == 1 									local name _al_correct_var_`=word("`label'",-1)'
		if strpos("`label'","_al_original_var_") == 1 										local name `label'
		if strpos("`label'","Current Value of Variable ") == 1 								local name _al_original_var_`=word("`label'",5)'
		if strpos("`label'","Value type of Variable ") == 1 | strpos("`label'","_al_var_type_") == 1 	local name _al_type_`v'
		else if strpos("`label'","_al_var_") == 1 												local name `label'
		if strpos("`label'","Name of Variable ") == 1 										local name _al_var_`=word("`label'",4)'
		
		if "`name'" == "_al_assertion_syntax" local part list
		if "`name'" == "_al_entry" local part values
		if "`name'" == "" & "`part'" == "ids" local ids `ids' `v'
		if "`name'" == "" & "`part'" == "list" local list `list' `v'
		if "`name'" != "" & "`name'" != "`v'" rename `v' `name'
	}
	foreach v in _al_check_sequence _al_assertion_syntax _al_entry _al_var_1 _al_original_var_1 _al_correct_var_1 {
		capture confirm variable `v', exact
		if _rc != 0 exit
	}
	c_local oldids `ids'
	c_local oldlist `list'

end

********************************************************************************
********************************************************************************
******						Check Input Options 						   *****
********************************************************************************
********************************************************************************

program check_options

syntax [, KEEP(varlist) LIST(varlist) IDlist(varlist) CHECKlist(varlist) ///
		   EXCEL(string asis) SHEET(string asis) FIX HOLD(string asis) ]
	qui {	   
		* Running syntax checks...
		local exitflag 0
		
		* Check for characters that cannot be in the name of a sheet
		* This is first because some of them would cause an error below
		local badchar 0
		foreach n in 34 39 42 47 58 63 91 92 93 96 {
			if strpos(`"`macval(sheet)'"', char(`n')) > 0 local badchar 1
		}
		if `badchar' == 1 {
			noi di as error `"SHEET cannot contain an apostrophe, a quotation mark or any of these characters: : \ / ? * [ ]"'
			noi di as error "Exiting program"
			exit 99
		}
		
		* The list option is a synonym for the keep option; park
		* the contents of list inside keep before proceeding
		* Removing any duplicate values
		local llist
		foreach v in `keep' `list' {
			local llist `llist' `v'
			local ullist  : list uniq llist
			*local llist   : list sort ullist
			local llist `ullist'
		}
		
		local keep `llist'
				
		* If EXCEL is populated, make sure sheet is populated
		c_local sheetmessage
		if "`excel'" != "" & "`sheet'" == "" c_local sheetmessage "Assertlist warning: Since option SHEET was not provided the SHEET will be populated with ASSERTION CHECK SEQUENCE number:" 
		noi di "`sheetmessage'"
		* If IDLIST is not set, create var name _al_obs_number
		*if "`idlist'" == ""  {
			capture confirm variable _al_obs_number, exact
			if _rc==0 {
				noi di as error "Assertlist error: This dataset already " ///
								"contains a variable named _al_obs_number."
				noi di as error "The assertlist program always generates a " ///
								"variable with that name."
				noi di as error "Rename or drop variable _al_obs_number " ///
								"and rerun assertlist."
				noi di as text "`msg'"
				local exitflag 1
			}
			else {
				gen long _al_obs_number = _n
				label variable _al_obs_number "Dataset row number"
				local idlist _al_obs_number `idlist'
				local idlist : list uniq idlist
				save "`hold'", replace
			}
		*}
		
		local checklist : list uniq checklist
		
		* Dates cannot be IDs: they are written to Excel as text, so assertlist_replace
		* could not use them to find the row
		local dateids
		foreach v in `idlist' {
			local idfmt : format `v'
			if regexm("`idfmt'","^%-?[td]") local dateids `dateids' `v'
		}
		if "`dateids'" != "" {
			noi di as error "Assertlist error: IDLIST cannot include variables with a date or time format: `dateids'"
			noi di as error "Make a copy without the format and use that instead, such as: " ///
							"gen double id_`=word("`dateids'",1)' = `=word("`dateids'",1)'"
			noi di as text "`msg'"
			
			local exitflag 1
		}
		
		* If FIX is populated, check required variables
		if "`fix'"!="" & ("`idlist'"=="" | "`checklist'"=="" | "`excel'"=="" ) {
			noi di as error "Assertlist error: You must specify the " ///
							"CHECKLIST and EXCEL options with the FIX option."
			noi di as text "`msg'"
							
			local exitflag 1
		}
		
		* Check that user does not use FIX as ending of sheet name
		if lower(substr("`sheet'",-4,.)) == "_fix" & "`fix'" == "" {
		    noi di as error `"SHEET cannot end with the suffix "_fix" as this "' ///
							"is used by the assertlist program to identify tabs"
							
			noi di as text "`msg'"
			
			local exitflag 1
		}
				
		* Check that user does not name the sheet Assertlist_Summary
		* Excel ignores case in sheet names
		if lower("`sheet'") == "assertlist_summary" {
			noi di as error "SHEET cannot be Assertlist_Summary as this sheet " ///
							"is used by the assertlist program to hold the summary"
							
			noi di as text "`msg'"
			
			local exitflag 1
		}
		
		* Trim SHEET to 27 characters if needed, add fix suffix
		if "`fix'"!=""	{
			local sheet "`=substr("`sheet'",1,`=min(27,`=strlen("`sheet'")')')'_fix"
			* Remove any double __ from the name
			local sheet "`=subinstr("`sheet'","__","_",.)'"
		}
		
		* Trim SHEET to 31 characters if need
		local sheet  "`=substr("`sheet'",1,`=min(31,`=strlen("`sheet'")')')'"
		
		* Check that if FIX option is not set, CHECKLIST is empty
		if "`fix'"=="" & "`checklist'"!=""  {
				noi di ""
				noi di as input "Assertlist warning: Assertlist will ignore " ///
				"CHECKLIST values as they are only used with the FIX option."
				noi di as text "`msg'"
				local checklist 
		}
		
		* If FIX and KEEP are populated we want to set idlistpluskeep syntax to be used in messages
		* And create a variable with both lists
		local idandkeeplist `idlist' 
		if "`fix'" != "" local idandkeeplist `idandkeeplist' `keep'
		local idandkeeplist : list uniq idandkeeplist
		local idlistpluskeep IDLIST
		if "`keep'"!="" & "`fix'" != "" local idlistpluskeep IDLIST and LIST
	
		* Create local to check for variables that will be created
		if "`fix'"!="" {
			* For all variables provided in syntax...
			local varlist_fix
		
			forvalues i =1/`=wordcount("`checklist'")' {
				foreach v in var_`i' var_type_`i' ///
					original_var_`i' corrected_var_`i' {

					local varlist_fix `varlist_fix' `v'
				}
			}
		}
		
		* Add additional vars that will be created to this local
		local varcheck tag check_sequence assertion_syntax `varlist_fix'
		
		* Create local of unique keep idlist and checklist variables
		foreach v in `idlist' `keep' `checklist' {
			local llist2 `llist2' `v'
			local ullist  : list uniq llist2
			*local llist   : list sort ullist
			local llist2 `ullist'
		}
		
		local varkeep `llist2'
		

		* Identify if vars generated in this program exist in kept variables 
		foreach v in `varkeep' {
			* Check to see if generated vars exist in vars that are kept
			* If they do, user will need to rename vars and program will exit.
			foreach l in `varcheck' review_OK_or_UNABLE {
				if "`v'"=="_al_`l'" {
					noi di as error "Assertlist error: Variable `v' is " ///
									"generated as a new variable in "    ///
									"assertlist program and exists in  " ///
									"current dataset."
					noi di as error "Rename variable `v' and rerun program."
					noi di as text "`msg'"
					local exitflag 1
				}
			}
		}
		
		* These names cannot be anywhere in the dataset
		foreach l in asrt assertion_syntax tag check_sequence {
			local v _al_`l'
			capture confirm variable `v', exact
			if _rc == 0 & !`: list v in varkeep' {
				noi di as error "Assertlist error: This dataset already contains a variable named `v'."
				noi di as error "The assertlist program always generates a variable with that name."
				noi di as error "Rename or drop variable `v' and rerun assertlist."
				noi di as text "`msg'"
				local exitflag 1
			}
		}
		
		* Check to see if IDLIST provided uniquely identifies respondent
		* If it does not, send warning to screen
		* _al_obs_number is always unique, so check only the variables the user listed
		local obsvar _al_obs_number
		local useridlist : list idlist - obsvar
		if "`useridlist'" != "" {
			tempvar unique
			bysort `useridlist': gen `unique'=_n
			summarize `unique'
			
			if `=r(max)' > 1 {
				noi di ""
				noi di as input "Assertlist warning: Variables provided in IDLIST do " ///
			"not uniquely identify each row. The program will continue, but " ///
			"be aware that this could create undesirable consequences when running " ///
			"assertlist_replace after fixing some of the values; " ///
			"we advise you to revise the IDLIST."
			noi di ""
			noi di as text "`msg'"
			}
		}
	
		* Set global AL_SEQ to 1 as default
		global AL_SEQ 1
		
		* Clean up excel file to remove extension
		* Check to see if excel sheet already exists
		* If it does, grab the sequence number
		* Grab the latest row number
		if "`excel'"!="" {
		
			* If the user specified a .xls or .xlsx extension, strip it off here
			if lower(substr("`excel'",-4,.)) == ".xls"  ///
				local excel `=substr("`excel'",1,length("`excel'")-4)'
			if lower(substr("`excel'",-5,.)) == ".xlsx" ///
				local excel `=substr("`excel'",1,length("`excel'")-5)'
					
			* Check to see if the Excel file for the log already exists
			capture import excel using "`excel'.xlsx", describe
			* If the file does not exist, r() may still hold results from an earlier command
			local f .
			if _rc == 0 local f `=r(N_worksheet)'
					
			if "`f'"=="." local f 0 
			local summaryexists 0
			local sheetexists 0
			
			* If the EXCEL file exists, check to see if Assertlist_Summary 
			* already exists as a tab. SHEET is checked below. Two locals will be set and 
			* used later on to identify if the results need to be appended
			if `f'!=0 {
				forvalues sheetn=1/`f' {
					if "`=r(worksheet_`sheetn')'" == "Assertlist_Summary" 	local summaryexists 1
				}		
			}
				
			* If the Assertlist_Summary tab already exists, grab the check_sequence value
			if `summaryexists'==1 {
				capture import excel using "`excel'.xlsx", ///
					sheet("Assertlist_Summary") firstrow clear 
				capture confirm variable _al_check_sequence
				if _rc != 0 {
					noi di as error "Assertlist error: `excel'.xlsx has already been " ///
									"through assertlist_cleanup, so new output cannot be added."
					noi di as error "Specify a new EXCEL file, or the original file if you " ///
									"used the NAME option with assertlist_cleanup."
					noi di as error "Exiting program"
					exit 99
				}
				summarize _al_check_sequence
				global AL_SEQ `=r(max) + 1'
			}
			
			* check to see if SHEET needs to be changed to SEQUENCE NUMBER
			if "`sheet'" == "" 		local sheet $AL_SEQ
			if "`sheet'" == "_fix" 	local sheet ${AL_SEQ}_fix
			
			* Check to see if SHEET already exists as a tab. This must be after the default name is
			* set, or the new results would replace a sheet that has that name
			if `f'!=0 {
				capture import excel using "`excel'.xlsx", describe
				forvalues sheetn=1/`f' {
					* Excel ignores case in sheet names, so use the name already in the file
					if ustrlower("`=r(worksheet_`sheetn')'") == ustrlower("`sheet'") {
						local sheetexists 1
						local sheet `=r(worksheet_`sheetn')'
					}
				}		
			}
			
			* If SHEET does not exist, set local ROW to 2
			if `sheetexists'==0 local row 2
			
			* set local to count how many words in checklist
			local num `=wordcount("`checklist'")'
			
			* If SHEET already exists grab data to know where to export to 
			* IDlist previously used
			if `sheetexists'==1 { 
				import excel using "`excel'.xlsx", sheet("`sheet'") firstrow clear
				
				* Check to see the number of variables that were previously checked
				describe, varlist
				
				* grab the row number to know where we need to export to
				* Add 1 to go to the next row
				local row `=r(N) + 2'
				
				* Grab the original varlist from sheet
				* This will help you confirm if the new vars match the old
				unab orgvarlist : _all 
															
				* Grab the list of variables used in previous IDlist and LIST if specified
				* This list will initially include variables _al_check_sequence 
				* and _al_num_var_checked, these will be excluded from list below
				* When actual check occurs.
				if "`fix'"!="" {
					* Double check that IDlist and LIST provided is the same as previously used
					local e
					local estart 3
					foreach v of varlist * {
						if strpos("`e'","_al_var_1")==0  {
							local e `e' `v' 
						}
					}
				}
				* Now do it for the non-fix sheets
				* Double check that IDlist and provided is the same as previously used
				else {
				    local estart 2
					local e
					foreach v of varlist * {
						if strpos("`e'","_al_assertion_syntax")==0 {
							local e `e' `v'
						}	
					}
				}
					
				* Determine the number of words in previous IDlist and LIST
				* Need to subtract 1 as _al_assertion_syntax is included in list
				local enum = `= wordcount("`e'") - 1'
				
				* Create local with the old IDLIST and LIST
				* Start at the 3rd word in `e' as the first two are 
				* check_sequence and num_var_checked
				local elist
				forvalues i = `estart'/`enum' {
					* Exclude _al_assertion_syntax, _al_tag and the column for the result of a review
					if !inlist("`=word("`e'",`i')'","_al_assertion_syntax","_al_tag","_al_review_OK_or_UNABLE") local elist `elist' `=word("`e'",`i')'
				}
									
				if "`idandkeeplist'"!="`elist'" {
					noi di as error "Assertlist error: `idlistpluskeep'(`idandkeeplist') does not match `idlistpluskeep'(`elist') "
					noi di as error "previously used on SHEET `sheet'"
					noi di as error "Either change `idlistpluskeep' to match or change SHEET and rerun."
					noi di as text "`msg'"
					local exitflag 1
				}
				
				* The user may have added columns to the right of a FIX sheet, such as notes
				* Do not write over them if this assertion needs more columns than the sheet has
				if "`fix'" != "" {
					local fixcolumns 0
					local usercolumns
					local afterids 0
					foreach v in `orgvarlist' {
						if "`v'" == "_al_var_1" local afterids 1
						if `afterids' == 1 & substr("`v'",1,4) == "_al_" local ++fixcolumns
						if `afterids' == 1 & substr("`v'",1,4) != "_al_" local usercolumns `usercolumns' `v'
					}
					if "`usercolumns'" != "" & 4 * `num' > `fixcolumns' {
						noi di as error "Assertlist error: SHEET `sheet' has columns that assertlist did not make: `usercolumns'"
						noi di as error "This CHECKLIST has more variables than the sheet has room for, so those columns would be overwritten."
						noi di as error "Specify a new SHEET and rerun."
						noi di as text "`msg'"
						local exitflag 1
					}
				}
			}
		}	
		
		
		* If any of the above errors exist, exit program
		if `exitflag'==1 {
			noi di as error "Exiting program due to error(s) listed above"
			exit 99
		}
		
		else {
			* Pass through all the locals that will be used later on
			foreach v in keep varkeep row excel num varnum sheet summaryexists ///
				sheetexists checklist idlist orgvarlist idandkeeplist idlistpluskeep {
				
				c_local `v' ``v''
			}
		}
	}
end

********************************************************************************
********************************************************************************
******						Write Excel Summary Tab 					   *****
********************************************************************************
********************************************************************************

program define write_xl_summary

	syntax, ASSERTION(string asis) EXCEL(string asis) HOLD(string asis) ///	
			SUMMARYexists(int) SHEET(string asis) ///
			[IDLIST(varlist) KEEP(varlist) CHECKLIST(varlist) SHEETMSG(string asis) FORMAT SIMPLIFY REVIEWED] 

	qui {
		* Write Summary tab...
			
		* Bring in file
		use "`hold'", clear	
				
		* Create post file that will be used as log
		tempname handle
		tempfile results
			
		* Create a log file that will be used to capture how many passed 
		* and failed each assertion
		postfile `handle' _al_check_sequence ///
			str2045 _al_assertion_syntax ///
			str2045 _al_tag                   ///
			double(_al_total _al_number_passed _al_number_failed) ///
			str2045(_al_note1 _al_sheet _al_idlist _al_list _al_checklist) using "`results'"
		
		* Count how many passed and failed the logical statement
		* noi di as text "Counting # that passed & failed the assertion..."
		count if _al_asrt == 1
		local passed = r(N)
			
		count if _al_asrt == 0
		local num_fail = r(N)
		
		* These failed, too, but are not listed because they were reviewed earlier
		count if _al_asrt == 2
		local num_reviewed = r(N)
		
		if "`idlist'" == "_al_obs_number" local idlist2 `idlist'
		else local idlist2 =subinstr("`idlist'","_al_obs_number","",.)

		* Determine if all observations passed the assertion
		if `num_reviewed' > 0 {
			local all_fail = `num_fail' + `num_reviewed'
			reviewed_message `all_fail' `num_reviewed'
			local message2
			if `num_fail' > 0 {
				noi di "`sheetmsg'${AL_SEQ}"
				local message2 " See appropriate tab for the others."
				local othersheet `sheet'
			}
			noi di as text "`message'"
			if `num_fail' > 0 noi di as text "See tab `sheet' for the others."
			
			post `handle' ($AL_SEQ) (`"`assertion'"') ("`=_al_tag'") ///
				(`=`passed' + `all_fail'') (`passed') (`all_fail') ///
				("`message'`message2'") ("`othersheet'") ("`idlist2'") ("`keep'") ("`checklist'")
		}
		else if `num_fail' == 0 {
			noi di as text "All observations passed the assertion."
			
				
			post `handle' ($AL_SEQ) (`"`assertion'"') ("`=_al_tag'") ///
				(`=`passed' + `num_fail'') (`passed') (`num_fail') ///
				("All observations passed the assertion.") ///
				("") /// //("Tab `sheet' will not contain any output for this assertion") ///
				("`idlist2'") ("`keep'") ("`checklist'")	
		}
		else {
			noi di "`sheetmsg'${AL_SEQ}"
						
			if `num_fail' == 1 {
				noi di as text ///
				"`num_fail' observation failed the assertion; see tab `sheet' for more details."
				
				post `handle' ($AL_SEQ) (`"`assertion'"') ("`=_al_tag'") ///
					(`=`passed' + `num_fail'') (`passed') (`num_fail') ///
				("`num_fail' observation failed the assertion. See appropriate tab for details.") ///
				("`sheet'") ("`idlist2'") ("`keep'") ("`checklist'")	
			}
			
			if `num_fail'  > 1 {
				noi di as text ///
				"`num_fail' observations failed the assertion; see tab `sheet' for more details."
				
				post `handle' ($AL_SEQ) (`"`assertion'"') ("`=_al_tag'") ///
					(`=`passed' + `num_fail'') (`passed') (`num_fail') ///
				("`num_fail' observations failed the assertion. See appropriate tab for details") ("`sheet'") ///
				("`idlist2'") ("`keep'") ("`checklist'")	
			}
		}		
		
		* Close postfile
		capture postclose `handle'	
		
		use "`results'", clear
		
		compress
		
		* Export results to Summary tab
		if `summaryexists'==1 export excel using "`excel'.xlsx", sheet("Assertlist_Summary") ///
			sheetmodify cell(A`=$AL_SEQ+1')  
		
		if `summaryexists'==0 export excel using "`excel'.xlsx", sheet("Assertlist_Summary") ///
						sheetreplace cell(A1) firstrow(variable)
						
		* The number of rows that were reviewed earlier goes to the right of the other columns
		if "`reviewed'" != "" mata: assertlist_reviewed_count("`excel'.xlsx", `=$AL_SEQ+1', `num_reviewed')
		
		* Format Summary Page
		if "`format'" != "" format_sheet, excel(`excel') sheet(Assertlist_Summary) `simplify'
	}	
end

********************************************************************************
********************************************************************************
******							Trimdown Dataset 						   *****
********************************************************************************
********************************************************************************

program define trimdown

	syntax ,  KEEP(varlist) HOLD(string asis) IDlist(varlist)
	
	qui {
		* Drop if passed assertion, or if reviewed earlier (2)...
		drop if inlist(_al_asrt,1,2,.)

		* Only keep the variables needed for output
		keep `keep' _al_assertion_syntax _al_tag _al_check_sequence 
				
		* Put variables in order
		order _al_check_sequence `idlist' _al_assertion_syntax _al_tag `keep'
		
		* Save tempfile with new changes
		save "`hold'", replace	
	}	
end

********************************************************************************
********************************************************************************
******						Write Excel Fix Tab 						   *****
********************************************************************************
********************************************************************************

program define write_fix_sheet

syntax, EXCEL(string asis) SHEET(string asis) IDlist(varlist) CHECKlist(varlist) ///
		SHEETexists(int) HOLD(string asis) ROW(int) NUM(int) ///
		[, KEEP(varlist) ORGVARLIST(string asis) FORMAT]
		
		
	qui {
		* Create data for fix tab...
		use "`hold'", clear
		
		* Create a var that counts how many vars need checked
		* These will be provided in the syntax through checklist
		gen _al_num_var_checked=`num'
						
		* Create new vars that will be used in the Excel spreadsheet
		* to show the old var value, correct value 
		* Create 4 variables for each var in CHECKLIST
		local p
		forvalues i =1/`num' {	
			
			gen _al_var_`i' = word("`checklist'",`i')
			
			gen `: type `=word("`checklist'",`i')'' _al_original_var_`i'=`=word("`checklist'",`i')'
			
			* Create variable with the vartype for the concatenate function
			gen _al_var_type_`i' = "`: type `=word("`checklist'",`i')''"
			
			* If the variable has a date or time format, give the new var the same format
			local datefmt : format `=word("`checklist'",`i')'
			if regexm("`datefmt'","^%-?[td]") format `datefmt' _al_original_var_`i'
			
			gen _al_correct_var_`i'=.
														
			local p `p' _al_var_`i' _al_var_type_`i' _al_original_var_`i' ///
				_al_correct_var_`i' 
			
			* Check to see if checklist var is part of idlist and keep combined local
			* If not, drop
			local checkvar `=word("`checklist'",`i')'
			local idandkeep `idlist' `keep'
			if !`: list checkvar in idandkeep' drop `checkvar'
		}
			
		* Create one empty column where the reviewer can record what they found if no correction
		* is needed. Sheets made before version 2.29 do not have it, and their columns stay as they are
		local review
		if `sheetexists' == 0 | strpos(" `orgvarlist' "," _al_review_OK_or_UNABLE ") > 0 {
			local review _al_review_OK_or_UNABLE
			gen `review' = ""
		}
		else noi di as text "Sheet `sheet' was made by an earlier version of assertlist. It has no column for the result of a review, and none is added."
		
		* Order variables
		order _al_check_sequence _al_num_var_checked ///
			`idlist' _al_assertion_syntax _al_tag `keep' `review' `p' 
		
		times_to_text
		
		save "`hold'", replace
		
		* If the fix sheet exists...
		if `sheetexists'==1 {
			* Append new results to existing spreadsheet
			noi di as text "Appending results to pre-existing " ///
						   "`excel'.xlsx sheet(`sheet')." 
			
			export excel using "`excel'.xlsx", sheet("`sheet'") sheetmodify ///
				cell(A`row') datestring("%tdDD/Mon/CCYY") nolabel
				
			* Export all the variable names 
			unab newvarlist: _all
			
			* If the new variable names do not match the old
			* Add the all the variable names to the spreadsheet
			if "`newvarlist'"!="`orgvarlist'" {
				local c 1
				foreach v in `newvarlist'  {
					local head`c' `v'
					* Names that are already on the sheet are left as they are
					local skip`c' = `c' <= wordcount("`orgvarlist'")
					
					local ++c
				}
				mata: assertlist_header("`excel'.xlsx", "`sheet'", `=`c'-1')
			}
		}
		
		else {
			export excel using "`excel'.xlsx", sheet("`sheet'") ///
				sheetreplace firstrow(var) nolabel datestring("%tdDD/Mon/CCYY") 	 
		}
		
		* Format the spreadsheet

		* Identify which columns will be highlighted
		* The first one is the column of _al_correct_var_1
		unab columns : _all
		local firstcorrect _al_correct_var_1
		local hi : list posof "`firstcorrect'" in columns
		
		* Format Fix Sheet
		if "`format'" != "" format_sheet, excel(`excel') sheet(`sheet') highlight(`hi')
	}	
end		 

********************************************************************************
********************************************************************************
******				Write times and non-daily dates as text				   *****
********************************************************************************
********************************************************************************
* export excel writes every date with the one daily format in datestring().
* That is wrong for %tc, %tm, %tq and the other formats that do not count days,
* so change those variables to text first. export excel also writes left-justified
* daily dates, such as %-td, as plain numbers, so change them too.

program define times_to_text

	foreach v of varlist * {
		local fmt : format `v'
		if regexm("`fmt'","^%-?t[^d]") | regexm("`fmt'","^%-t?d") {
			local fmt = subinstr("`fmt'","-","",1)
			if regexm("`fmt'","^%t?d") local fmt %tdDD/Mon/CCYY
			if inlist(substr("`fmt'",1,3),"%tc","%tC") local fmt = substr("`fmt'",1,3) + "DD/Mon/CCYY_HH:MM:SS"
			tempvar text
			gen `text' = string(`v',"`fmt'") if !missing(`v')
			order `text', after(`v')
			drop `v'
			rename `text' `v'
		}
	}

end

********************************************************************************
********************************************************************************
******						Write Excel No-Fix Tab						   *****
********************************************************************************
********************************************************************************

program define write_nofix_sheet
	
	syntax, EXCEL(string asis) SHEET(string asis) SHEETexists(int) ROW(int) ///
			[ ORGVARLIST(string asis) FORMAT]
	
	qui {
		* Create no fix tab...
		times_to_text
		
		* if not fixing...
		* Export results to nonfix sheet
		if `sheetexists'==0 {
			no di as text "Results will be saved to a new sheet " ///
						  "in `excel'.xlsx file; sheet(`sheet')."
						  
			export excel using "`excel'.xlsx", sheet("`sheet'") ///
				sheetreplace firstrow(var) nolabel datestring("%tdDD/Mon/CCYY") 
			
		}
		else {
			no di as text "Results will be appended to " ///
						  "pre-existing `excel'.xlsx file, " ///
						  "sheet(`sheet')."
						  
			* Confirm all variables from sheet exist in dataset
			* If they do not, set them as missing
			foreach v in `orgvarlist' {
				capture confirm var `v', exact
				if _rc != 0 {
					gen `v' = .
				}
			}
			
			order `orgvarlist'
							
			* If the Excel sheet already exists append new results 
			* to existing spreadsheet
			export excel using "`excel'.xlsx", sheet("`sheet'") ///
				sheetmodify cell(A`row') datestring("%tdDD/Mon/CCYY") nolabel
				
			* Now place the varnames
			* Create new local to be all varlist
			unab newvarlist: _all
			
			* Add the all the variable names to the spreadsheet
			* if the previous varlist and new varlist do not match
			if "`newvarlist'"!="`orgvarlist'" {
				local c 1
				foreach v in `newvarlist'  {
					local head`c' `v'
					* Names that are already on the sheet are left as they are
					local skip`c' = `c' <= wordcount("`orgvarlist'")
					
					local ++c
				}
				mata: assertlist_header("`excel'.xlsx", "`sheet'", `=`c'-1')
			}
		}
		
		* Format tab
		if "`format'" != "" format_sheet, excel(`excel') sheet(`sheet') 
	}
end

********************************************************************************
********************************************************************************
******							Format Excel Sheet						   *****
********************************************************************************
********************************************************************************
* Format tabs
program define format_sheet

	syntax , EXCEL(string asis) SHEET(string asis) [ HIGHLIGHT(integer 0) SIMPLIFY ] 
	
	qui {
		
		* Pull in Excel sheet to format
		* Grab the Excel data: Row count
		* use mata to populate table formatting
		mata: al_b = xl()
		mata: al_b.load_book("`excel'.xlsx")
		mata: al_b.set_mode("open")
		
		mata: al_b.set_sheet("`sheet'")
			
		* Determine the column widths
		noi import excel using "`excel'.xlsx", sheet("`sheet'") ///
		allstring clear
		describe
						
		local m_v=`=r(k)'
		local r_v=`=r(N)'
		
		* On a FIX sheet, do not format columns that the user added on the right
		local review 0
		if "`highlight'" != "0" {
			local i 0
			foreach v of varlist * {
				local ++i
				if substr(`v'[1],1,4) == "_al_" local m_v `i'
				if `v'[1] == "_al_review_OK_or_UNABLE" local review `i'
			}
		}
				
		local i 1
		foreach v of varlist * {
			tempvar `v'_l
			gen ``v'_l'=length(`v')
			summarize ``v'_l'
			local m`i'=min(`=`r(max)'+1',25)
			drop ``v'_l'
			local ++i
		}
		
		* Create fontid for bold that will be added when appropriate
		* Create a bold font
		mata: bold_font = al_b.add_fontid()
		mata: al_b.fontid_set_font(bold_font, "Calibri", 11, "black")
		mata: al_b.fontid_set_font_bold(bold_font, "on" )
		mata: al_b.fontid_set_font_italic(bold_font, "off" )  
		
		mata assertlist_header = al_b.add_fmtid()
		mata: al_b.fmtid_set_fontid(assertlist_header, bold_font)
		mata: al_b.fmtid_set_fill_pattern(assertlist_header, "solid","lightgray")
		mata: al_b.fmtid_set_horizontal_align(assertlist_header, "left")
		mata: al_b.fmtid_set_text_wrap(assertlist_header, "on")
		mata: al_b.set_fmtid(1,(1,`m_v'),assertlist_header)
		
		forvalues i = 1/`m_v' {
			* Set column width
			mata format_width_`m`i'' = al_b.add_fmtid()
			mata: al_b.fmtid_set_text_wrap(format_width_`m`i'', "on")
			mata: al_b.fmtid_set_column_width(format_width_`m`i'',`i',`i', `m`i'')
			mata: al_b.fmtid_set_horizontal_align(format_width_`m`i'', "left")
			mata: al_b.set_fmtid((2,`r_v'),`i',format_width_`m`i'')

		}
		
		* Highlight the correct values yellow
		if "`highlight'"!="0" {
		
			* Determine which rows need highlighted to pass through
			local hi
			forvalues i = `highlight'(4)`m_v' {
				local hi `hi' `i'
			}
			
			* FORMAT would remove the date format from corrections that were already typed
			foreach v in `hi' {
				mata: assertlist_dates(al_b, `v')
			}
			
			* Create fmtid for highlighting
			mata format_highlight = al_b.add_fmtid()
			mata: al_b.fmtid_set_fill_pattern(format_highlight, "solid","yellow")

			* The same for string variables, but with Excel's text format
			mata format_highlight_text = al_b.add_fmtid()
			mata: al_b.fmtid_set_fill_pattern(format_highlight_text, "solid","yellow")
			mata: al_b.fmtid_set_number_format(format_highlight_text, "text")

			foreach v in `hi' {
				mata: al_b.set_fmtid((2,`r_v'),`v', format_highlight)
				mata: assertlist_textcells(al_b, 1, `v', format_highlight_text)
			
				mata format_hide_`v' = al_b.add_fmtid()
				mata: al_b.fmtid_set_column_width(format_hide_`v',`=`v'-2',`=`v'-2',0)
			
				mata: al_b.set_fmtid((1,`r_v'),`=`v'-2',format_hide_`v')
			}
		}
		
		* The cells for the result of a review are light blue
		if `review' > 0 {
			mata format_review = al_b.add_fmtid()
			mata: al_b.fmtid_set_fill_pattern(format_review, "solid","lightblue")
			mata: al_b.fmtid_set_text_wrap(format_review, "on")
			mata: al_b.fmtid_set_horizontal_align(format_review, "left")
			mata: al_b.set_fmtid((2,`r_v'),`review',format_review)
		}
		
		* Hide columns the user does not need when SIMPLIFY is specified
		if "`simplify'" != "" & "`sheet'" == "Assertlist_Summary" {
			foreach v in 7 9 10 11 {
				mata format_hide_`v' = al_b.add_fmtid()
				mata: al_b.fmtid_set_column_width(format_hide_`v',`v',`v',0)
			
				mata: al_b.set_fmtid((1,`r_v'),`v',format_hide_`v')
			}
		}

		mata al_b.close_book()	
	}
end		

********************************************************************************
********************************************************************************

********************************************************************************
********************************************************************************
******					Write the column names in row 1					   *****
********************************************************************************
********************************************************************************
* This is used in place of putexcel, because putexcel set would replace the workbook that
* the user may have chosen with putexcel set. The names are in locals head1, head2, ...
* All are written at once, because opening and saving the file for each one is slow
* A column is left as it is if local skip# is 1
version 16
mata:
void assertlist_header(string scalar file, string scalar sheet, real scalar cols)
{
	class xl scalar		b
	real scalar			j

	b = xl()
	b.load_book(file)
	b.set_mode("open")
	b.set_sheet(sheet)
	for (j = 1; j <= cols; j++) {
		if (st_local("skip" + strofreal(j)) != "1") b.put_string(1, j, st_local("head" + strofreal(j)))
	}
	b.close_book()
}
end

********************************************************************************
********************************************************************************
******		Give Excel's text format to corrections of string variables	   *****
********************************************************************************
********************************************************************************
* Without it, Excel changes 0005 to 5 when it is typed. The data in memory are the sheet,
* imported as text. FIRST is the Excel row of observation 1
version 16
mata:
void assertlist_textcells(class xl scalar b, real scalar first, real scalar col, real scalar fmtid)
{
	string colvector	type
	real scalar			i, start

	// The type of the variable is two columns to the left of the corrected value
	type = substr(st_sdata(., col-2), 1, 3)
	start = 0
	for (i = 1; i <= rows(type); i++) {
		if (type[i] == "str" & start == 0) start = i
		if (start > 0 & (type[i] != "str" | i == rows(type))) {
			b.set_fmtid((start+first-1, (type[i] == "str" ? i : i-1)+first-1), col, fmtid)
			start = 0
		}
	}
}
end

********************************************************************************
********************************************************************************
******		Write dates typed as corrections as text, such as 06/Jan/2025  *****
********************************************************************************
********************************************************************************
* The data in memory are the sheet, imported as text, with the column names in observation 1.
* There a date is shown as a date and a number as a number. get_cell_type() knows only the
* date formats that are built into Excel
version 16
mata:
void assertlist_dates(class xl scalar b, real scalar col)
{
	string colvector	type, shown
	real colvector		number
	real scalar			i, x

	type = b.get_cell_type((1, st_nobs()), col)
	number = b.get_number((1, st_nobs()), col)
	shown = st_sdata(., col)
	for (i = 2; i <= st_nobs(); i++) {
		// With set dp comma, a number such as 1.5 is shown as 1,5
		if (type[i] == "string" | number[i] >= . | shown[i] == "" | strtoreal(subinstr(shown[i], ",", ".")) < .) continue
		// Excel counts days from 31dec1899 and has a day 29feb1900 that did not exist
		x = round((number[i] - 21916 + (number[i] < 60)) * 86400000)
		if (number[i] < 1) b.put_string(i, col, strofreal(x, "%tcHH:MM:SS"))
		else b.put_string(i, col, strofreal(x, (mod(x, 86400000) == 0 ? "%tcDD/Mon/CCYY" : "%tcDD/Mon/CCYY_HH:MM:SS")))
	}
}
end

********************************************************************************
********************************************************************************
******			Compare rows with those that were reviewed earlier			 *****
********************************************************************************
********************************************************************************
version 16
mata:
// Leave the beginning of the first returned result, such as r(mean, in local RETURNED, or leave it empty.
// Text in quotation marks does not count, and neither do functions such as floor() and cos()
void assertlist_returned(string scalar assertion)
{
	string scalar	code

	code = ustrregexra(assertion, char(96) + char(34) + ".*?" + char(34) + char(39), " ")
	code = ustrregexra(code, char(34) + "[^" + char(34) + "]*" + char(34), " ")
	st_local("returned", ustrregexm(code, "(?<![\w.])[res]\s*\([^()]*") ? ustrregexs(0) : "")
}

// Keep the rows with the assertion that is in the dataset now. The data in memory are the earlier sheet
void assertlist_same_assertion(string scalar hold)
{
	string scalar		current, now, assertion
	string colvector	earlier

	current = st_framecurrent()
	now = st_tempname()
	stata("frame create " + now)
	st_framecurrent(now)
	stata("use _al_assertion_syntax in 1 using " + char(34) + hold + char(34), 1)
	assertion = st_sdata(1, 1)
	st_framecurrent(current)
	stata("frame drop " + now)
	if (st_nobs() == 0) return
	earlier = st_sdata(., "_al_assertion_syntax")
	st_keepobsif(earlier :== assertion)
}

// 1 if two values are the same. Both are text, as they are shown in a workbook.
// The difference between float and double, such as 0.1 stored as each, is not a change in a value,
// and neither is a difference after the 14th digit. Whole numbers must be equal
real scalar assertlist_same_value(string scalar earlier, string scalar now, real scalar isnumber)
{
	real scalar	x, y

	if (earlier == now) return(1)
	if (!isnumber) return(0)
	// With set dp comma, 1.5 is shown as 1,5
	x = strtoreal(subinstr(earlier, ",", "."))
	y = strtoreal(subinstr(now, ",", "."))
	if (x >= . | y >= .) return(0)
	if (x == y) return(1)
	if (x == floor(x) & y == floor(y)) return(0)
	if (reldif(x, y) < 1e-14) return(1)
	return(floatround(x) == floatround(y) & (reldif(x, floatround(x)) < 1e-14 | reldif(y, floatround(y)) < 1e-14))
}

// Set MATCH to 1 for each row that was reviewed earlier. The data in memory are the values now
void assertlist_find_reviewed(string scalar oldframe, string scalar ids, string scalar found, string scalar whichnumeric,
	string scalar listed, string scalar checklist, string scalar match)
{
	string scalar		current, sep
	string matrix		oldid, oldname, oldvalue, oldlist, nowid, nowvalue
	string colvector	oldkey, nowkey
	string rowvector	names, list, check, compared
	real rowvector		isnumber, hits
	real scalar			i, j, k, n, col, same
	transmorphic		A

	names = tokens(found)
	isnumber = strtoreal(tokens(whichnumeric))
	list = tokens(listed)
	check = tokens(checklist)
	sep = char(1)

	current = st_framecurrent()
	st_framecurrent(oldframe)
	n = 0
	while (_st_varindex("_al_original_var_" + strofreal(n+1)) < .) n++
	oldid = st_sdata(., tokens(ids))
	oldname = st_sdata(., "_al_var_" :+ strofreal(1..n))
	oldvalue = st_sdata(., "_al_original_var_" :+ strofreal(1..n))
	if (cols(list) > 0) oldlist = st_sdata(., list)
	st_framecurrent(current)
	
	nowid = st_sdata(., tokens(ids))
	if (cols(names) > 0) nowvalue = st_sdata(., names)
	
	oldkey = oldid[,1]
	nowkey = nowid[,1]
	for (k = 2; k <= cols(oldid); k++) {
		oldkey = oldkey :+ sep :+ oldid[,k]
		nowkey = nowkey :+ sep :+ nowid[,k]
	}
	A = asarray_create()
	asarray_notfound(A, J(1, 0, .))
	for (j = 1; j <= rows(oldkey); j++) asarray(A, oldkey[j], (asarray(A, oldkey[j]), j))
	
	for (i = 1; i <= rows(nowkey); i++) {
		hits = asarray(A, nowkey[i])
		for (j = 1; j <= cols(hits); j++) {
			same = 1
			compared = J(1, 0, "")
			for (k = 1; k <= n + cols(list) & same; k++) {
				if (k <= n) compared = compared, oldname[hits[j],k]
				else compared = compared, list[k-n]
				if (compared[k] == "") continue
				col = assertlist_position(compared[k], names)
				if (col == 0) same = 0
				else same = assertlist_same_value((k <= n ? oldvalue[hits[j],k] : oldlist[hits[j],k-n]), nowvalue[i,col], isnumber[col])
			}
			// A variable that is checked now must have been shown to the reviewer
			for (k = 1; k <= cols(check) & same; k++) same = assertlist_position(check[k], compared) > 0
			if (same) {
				st_store(i, match, 1)
				break
			}
		}
	}
}

real scalar assertlist_position(string scalar name, string rowvector names)
{
	real scalar	k

	for (k = 1; k <= cols(names); k++) if (names[k] == name) return(k)
	return(0)
}

// Set _al_asrt to 2 for the rows in the frame. The dataset is in the order of _al_obs_number
void assertlist_mark_reviewed(string scalar nowframe)
{
	string scalar	current
	real colvector	obs

	current = st_framecurrent()
	st_framecurrent(nowframe)
	obs = st_nobs() == 0 ? J(0, 1, .) : strtoreal(st_sdata(., "_al_obs_number"))
	st_framecurrent(current)
	if (rows(obs) > 0) st_store(obs, "_al_asrt", J(rows(obs), 1, 2))
}

// Write the number of rows that were reviewed earlier on the summary sheet
void assertlist_reviewed_count(string scalar file, real scalar row, real scalar number)
{
	class xl scalar	b
	string scalar		name
	real scalar			col

	name = "_al_number_reviewed"
	b = xl()
	b.load_book(file)
	b.set_mode("open")
	b.set_sheet("Assertlist_Summary")
	col = 12
	while (b.get_string(1, col) != "" & b.get_string(1, col) != name) col++
	b.put_string(1, col, name)
	b.put_number(row, col, number)
	b.close_book()
}
end
