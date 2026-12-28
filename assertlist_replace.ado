*! assertlist_replace version 1.14 - Biostat Global Consulting - 2026-12-28
* This program can be used after assertlist and assertlist_cleanup to pull the 
* replace statements from the Excel file and put them in a .do file.

*******************************************************************************
* Change log
* 				Updated
*				version
* Date 			number 	Name			What Changed
* 2018-09-27	1.00	MK Trimner		Original Version
* 2018-10-17	1.01 	MK Trimner		Added code to only put output if replace
*										statements in spreadsheet...else, error is
*										sent to screen.
*										Moved the renaming of variables due to var
*										label to a local and outside of varlist loop
*										This prevents an error if multiple variables are 
*										used in CHECKLIST and renamed earlier
*										Also changed the check for Current value
*										to include more words in strpos so that replace
*										statement is not included
* 2018-11-21  	1.02	MK Trimner		- Added subprogram that populates replace 
*										statements in dataset and excel file...
*										this was removed from original Assertlist program
*										to speed up this process.
*										- Formatted columns in replace spreadsheet
*										to show replace commands
*										-Corrected split up of comments to remove duplicate first and last word
* 2019-04-17			MK Trimner		Set global with Stata version and used fmtids for formatting when v15
* 2019-04-17	1.03	MK Trimner		- Added some clean up steps: 
* 2019-05-01							delete the fix file at the end of program
*										capture postclose mkt before setting up postfile in case of error
*										Removed code to add replace statement to excel file
*										as well as formatting since it is not needed
*										Removed additional code that was not needed due to this change
* 2020-03-20	1.04	MK Trimner		Cleaned up comments
* 2020-04-09	1.05	MK Trimner		Added code to drop the new LIST option from assertlist so it is not included in IDLIST
* 2020-08-13			MK Trimner		Changed the check for fix tabs to look for sheet names that end in _fix
* 2020-09-14	1.06	MK Trimner		Added code to allow for user to set value to missing using !MISSING!
*										This involved multiple changes throughout the program
*										Removed extra spaces in syntax written to .do file
*										Added two lines of ** at the top of .do file and cleaned up some comments
*										Cleaned up code to remove extra spaces
* 2024-03-28	1.07	MK Trimner		Updated to align with changes made to assertlist
* 										Put out to do file any rows without identifiers that will be ignored
*										Rename Observation Number in Dataset back to _al_obs_number
*										Drop rows where every column is blank
*										Allow corrections on rows added by the user if they have an ID and a variable name
*										Comment out corrections that are missing an ID or variable name and
*										add a count of them to the top of the .do file when there are conflicts
* 2026-12-22			Claude			Change log only, no change to the code. The entries listed here were
*										written by Claude from the Git history. The edits they describe were made
*										by MK Trimner on the dates shown:
*										2019-04-17: the entry with no version number
*										2020-08-13: the entry with no version number
*										1.07 (2024-03-28): the last 5 lines
* 2026-12-22	1.08	Claude for D Rhoda	Requires Stata 16 or later
*										IDs and corrected values are written without rounding
*										String IDs such as 0003 stay strings
*										Corrections are no longer lost if the last FIX sheet has none
*										Assertions that contain quotation marks no longer cause an error
*										If IDLIST was not specified, the row number (_n) identifies the row
*										Uses a tempfile instead of fix.dta in the current folder
*										Data in memory is preserved
*										A LIST name that begins an ID name, such as hh and hhid, no longer causes an error
*										A correction with no variable name no longer stops the other corrections in its row
*										If a row added by the user has no value type, it is looked up in DATASET1
* 2026-12-22	1.09	Claude for D Rhoda	Each corrected value is read by the type of its own cell. Before, a date in the
*										same column as other values could change those values or the date
*										Dates and times are converted to the unit of the variable
*										A date that cannot be used is commented out, with the reason
*										Text that contains quotation marks, ` or $ is written with char()
*										DOFILE can include spaces
*										Removed the lines that began with capture program drop
*										!MISSING! can be typed in upper or lower case, with spaces before or after it
*										Text typed for a numeric variable is commented out, with the reason
*										Corrected text can have about 1900 characters. Longer text is commented out, with
*										the reason. Before, text over about 1000 characters was cut off
*										A sheet that ends in _fix but was not made by assertlist is skipped
*										Renamed the postfile handle mkt to al_post_handle
*										Corrected typos
*										Reads the new column name Assertion Syntax as well as Assertion Syntax That Failed
* 2026-12-22	1.10	Claude for D Rhoda	Typed dates are read correctly whatever their Excel date format. Version 1.09 read only
*										the formats that are built into Excel, and used Excel's own number for the others
*										A time without a date is commented out, with the reason
*										Cells are read all at once. Version 1.09 was slow with many corrections
*										Only the columns before the assertion are IDs, so the user can add columns for notes
*										A date typed for a numeric variable that is not a date is commented out, with the reason
*										A note is added if Excel stored a number for a string variable, or for a string ID in a
*										row added by the user, because zeros at the beginning are lost
*										Text can contain line breaks
*										COMMENTS, DATE and REVIEWER can contain quotation marks
*										Exit if DATASET1 and DATASET2 are the same
* 2026-12-22	1.11	Claude for D Rhoda	Corrected comments, and the grammar of two lines in the .do file
*										A corrected value cell with only spaces is treated as empty. Before, a text
*										variable was set to spaces
*										If an ID cell is empty, the row is found with missing(), because the cell is empty
*										for .a to .z as well as for .
* 2026-12-25	1.12	Claude for D Rhoda	Read the column where a reviewer records what they found if no correction is needed
*										The entries are OK and UNABLE. Rows with an entry and no correction are listed as
*										comments in the .do file. An entry that is not one of these is reported
*										A correction in a row that also has one of these entries is not used
*										Show how many rows were corrected, confirmed, not checked and not reviewed
*										A .do file is written if there are entries, even if there are no corrections
*										The characters that begin a comment, or continue a line, are written with spaces between
*										them if they are in TAG, COMMENTS, REVIEWER or DATE. Before, they could hide the
*										corrections below them in the .do file, with no error message
* 2026-12-26	1.13	Claude for D Rhoda	DATASET1 and DATASET2 can have a period in the name, such as survey_v1.2
*										The note Check is kept if the same value is on more than one sheet
*										The row shown for a conflict is the row in Excel. Before, rows without a correction were not counted
*										A row with a correction that is not used, or an entry that is not OK or UNABLE, always counts as
*										Needs attention. Before, it counted as Corrected if another correction in the row was used
*										A fix sheet that has no rows, because someone deleted or emptied them, is skipped. Before, it
*										stopped the program
*										A correction is commented out if DATASET1 has no variable with that name. Before, it stopped the
*										.do file
*										The .do file no longer says that information is missing if a correction is not used for another reason
* 2026-12-28	1.14	Claude for D Rhoda	If a FIX sheet has a column named Note or Notes, in upper or lower case, on the right, the note is
*										a comment above the correction in the .do file. Notes of rows marked OK or UNABLE are with the
*										results of the review
*										There, decimals of float variables are rounded, such as 175.88 (rounded). Before, they were
*										written as 175.8800048828125
*******************************************************************************
*
* Contact Dale Rhoda (Dale.Rhoda@biostatglobal.com) with comments & suggestions.
*
program define assertlist_replace

	version 16
	syntax  , EXCEL(string asis) [DOfile(string asis) DATE(string asis) ///
								REVIEWER(string asis) COMMENTS(string asis) ///
								DATASET1(string asis) DATASET2(string asis)]
								
	* Put the user's data back in memory when the program ends
	preserve
	
	noi di as text "Confirming excel file exists..."
	
	* If the user specified a .xls or .xlsx extension, strip it off here
	if lower(substr("`excel'",-4,.)) == ".xls"  ///
			local excel `=substr("`excel'",1,length("`excel'")-4)'
	if lower(substr("`excel'",-5,.)) == ".xlsx" ///
			local excel `=substr("`excel'",1,length("`excel'")-5)'
			
	* Remove .do from DOFILE
	if lower(substr("`dofile'",-3,.)) == ".do"  ///
			local dofile `=substr("`dofile'",1,length("`dofile'")-3)'
			
	* Remove .dta from DATASET1 and DATASET2
	forvalues i = 1/2 {
		if lower(substr("`dataset`i''",-4,.)) == ".dta"  ///
			local dataset`i' `=substr("`dataset`i''",1,length("`dataset`i''")-4)'
	}
	
	* If there is a period in the name, Stata does not add .dta by itself, so write it in the .do file
	forvalues i = 1/2 {
		local ending`i'
		if strpos("`dataset`i''",".") > 0 local ending`i' .dta
	}
	
	* The .do file saves DATASET2, so it must not be the same file as DATASET1
	if "`dataset1'" != "" {
		local file1 `dataset1'
		local file2 `dataset2'
		if "`file2'" == "" local file2 dataset_with_replaced_values
		forvalues i = 1/2 {
			local file`i' = lower(subinstr("`file`i''",char(92),"/",.))
			if !regexm("`file`i''","^([a-z]:)?/") local file`i' = lower(subinstr("`c(pwd)'",char(92),"/",.)) + "/" + "`file`i''"
			local file`i' = subinstr("`file`i''","/./","/",.)
		}
		if "`file1'" == "`file2'" {
			noi di as error "DATASET2 cannot be the same as DATASET1, because the .do file would replace the original dataset."
			noi di as error "Exiting program..."
			exit 99
		}
	}
	
	* Make sure file provided exists
	capture confirm file "`excel'.xlsx"
	if _rc!=0 {
		* If file not found, display error and exit program
		noi di as error "Spreadsheet provided in option EXCEL does not exist." ///
				" Current value provided was: `excel'"
					
		noi di as error "Exiting program..."
		exit 99
					
	}
	else {
		
		* If name not specified for dofile, set dofile name to default name
		if "`dofile'"=="" local dofile replacement_commands
	
		* Describe excel file to determine how many sheets are present
		capture import excel using "`excel'.xlsx", describe
		local f `=r(N_worksheet)'
				
		* Open post file 
		capture postclose al_post_handle
		tempfile fix
		postfile al_post_handle str100(sheet) float(sheetnum row varnum) str2045(tif trif assertion tag replacement varname comment corrections) long(excelrow) using "`fix'", replace
		
		* One observation for each row of the fix sheets, for the results of the review
		tempname reviews
		frame create `reviews' str100(sheet) sheetnum long(excelrow) byte(hascolumn byhand ncorrected) strL(entry code ids assertion tag values remark)

		* Go through each of the sheets to determine if they are fix
		local cleanup 0
		forvalues b = 1/`f' {
			capture import excel using "`excel'.xlsx", describe
			local sheet `=r(worksheet_`b')'
		
			* If they are, pull the replace statements
			if lower(substr("`sheet'",-4,.)) == "_fix" {

				* Import file
				noi di as text "Importing excel sheet: `sheet'..."
				capture import excel "`excel'.xlsx", sheet("`sheet'") firstrow clear
				local ours 0
				if _rc == 0 & c(k) > 0 {
					foreach v of varlist * {
						if inlist("`: var label `v''","_al_check_sequence","Assertion Sequence Number") local ours 1
					}
				}
				if `ours' == 0 {
					noi di as text "Sheet `sheet' was not made by assertlist, so it is skipped."
					continue
				}
				
				* If every row was deleted or emptied, there is nothing to read
				local rows 0
				foreach v of varlist * {
					qui count if !missing(`v')
					if r(N) > 0 local rows 1
				}
				if `rows' == 0 {
					noi di as text "Sheet `sheet' has no rows, so it is skipped."
					continue
				}
				assertlist_replace_reviews, excel(`excel') sheet(`sheet') sheetnum(`b') reviews(`reviews')
				assertlist_replace_cells, excel(`excel') sheet(`sheet')
				
				* Determine if there are any replace statements
				foreach v of varlist* {
					if strpos("`: var label `v''", "Blank Space") > 0 | strpos("`: var label `v''", "_al_correct")  {
						local cleanup 1
						qui count if !missing(`v')
						continue, break
					}
				}						
				* Cleanup so we are only looking at the relevant information
				if `cleanup' == 1 assertlist_replace_cleanup, sheet(`sheet') sheetnum(`b') excel(`excel') dataset1(`dataset1')
			}
		}
		
		postclose al_post_handle
		
		* If there are lines left from any sheet move on to the next steps
		use "`fix'", clear
		local corrections = _N
		frame `reviews': qui count if code != ""
		local entries = r(N)
		if `cleanup'==1 & `corrections' + `entries' > 0 {
			
			qui count if strpos(comment,"* Not used:") == 1
			if r(N) > 0 noi di as error "`r(N)' corrected value(s) could not be used. They are commented out in the .do file, with the reason."
			qui count if strpos(comment,"* Check:") == 1
			if r(N) > 0 noi di as error "`r(N)' corrected value(s) should be checked, because Excel stored a number for text. Look for Check in the .do file."
			
			* Identify duplicates and conflicts
			assertlist_replace_conflict, fixdata(`fix')
			
			* Count the rows by the result of the review, and show the counts
			assertlist_replace_count, fixdata(`fix') reviews(`reviews')
				
			* Open .DO file and add opening comments
			assertlist_replace_open, excel(`excel') dofile(`dofile') comments(`comments') ///
				date(`date') reviewer(`reviewer') dataset1(`dataset1'`ending1') dataset2(`dataset2'`ending2') counts(`counts')
		
			* Put the replace statements in .DO file
			assertlist_replace_commands, num(`c') fixdata(`fix') reviews(`reviews')
			
			* Add final save to .DO file
			file write replacement "save, replace" _n
			file close replacement
		}
		if `corrections' == 0 {
			noi di as error "No corrected values provided in spreadsheet."
			if `cleanup' == 1 & `entries' > 0 noi di as error "The .do file has only comments about the rows that were reviewed."
			if `cleanup' == 1 & `entries' == 0 assertlist_replace_count, fixdata(`fix') reviews(`reviews')
		}
	}
	
end

********************************************************************************
********************************************************************************
******							Clean up data							   *****
********************************************************************************
********************************************************************************
program assertlist_replace_cleanup

	syntax , SHEET(string asis)	SHEETNUM(string asis) EXCEL(string asis) [DATASET1(string asis)]

	noi di as text "Adding `sheet' to full dataset..."

	qui {
		* Create locals to populate var number
		forvalues i = 1/4 {
			local `i' 1
		}
		
		* Create local with name of variables to drop and rename
		local droplist
		local renamelist
		foreach v of varlist * {
			if strpos("`: var label `v''","Name of Variable") > 0 {
				local renamelist `renamelist' rename `v' _al_var_`1' 
				local ++1
			}
				
			if strpos("`: var label `v''", "Blank Space") > 0 {
				local renamelist `renamelist' rename `v' _al_correct_var_`2' 
				local ++2
			}
			
			if strpos("`: var label `v''", "Current Value of ") > 0 {
				local renamelist `renamelist' rename `v' _al_original_var_`3'
				local droplist `droplist'  _al_original_var_`3'
				local ++3
			}
			
			if strpos("`: var label `v''", "Value type of ") > 0 {
				local renamelist `renamelist' rename `v' _al_var_type_`4'
				local droplist `droplist'  _al_var_type_`4'
				local ++4
			}
			
			if "`v'"=="UserSpecifiedAdditionalInform" 	rename `v' _al_tag
			if inlist("`v'","AssertionSyntax","AssertionSyntaxThatFailed") 		rename `v' _al_assertion_syntax
			if "`v'"=="AssertionSequenceNumber"			rename `v' _al_check_sequence
			if "`v'"=="NumberofVariablesCheckedinA" 	rename `v' _al_num_var_checked
			if "`v'"=="ObservationNumberinDataset" 		rename `v' _al_obs_number
		}
				
		* split up the rename local to execute each command
		local c `=wordcount("`renamelist'")'
		tokenize `renamelist'
		forvalues i = 1(3)`c' {
			``i'' ``=`i'+1'' ``=`i'+2''
		}
		
		* The result of the review is needed below, so give it a name that does not depend on assertlist_cleanup
		foreach v of varlist * {
			if strpos("`: var label `v''","_al_review_") == 1 | strpos("`: var label `v''","If Not Corrected: ") == 1 rename `v' _al_entry
		}
		capture confirm variable _al_entry, exact
		if _rc != 0 gen _al_entry = "", before(_al_var_1)
		
		* The assertion and tag go in comments, so they must not end the comment or hide the lines below it
		foreach v in _al_assertion_syntax _al_tag {
			capture confirm string variable `v'
			if _rc == 0 mata: assertlist_replace_clean("`v'")
		}
		
		* Drop the variables from LIST option if specified
		local droplist
		foreach v of varlist _al_tag-_al_var_1 {
				if !inlist("`v'","_al_tag","_al_var_1","_al_entry") local droplist `droplist' `v'
		}
		
		* Now drop the LIST option variables so they are not included in IDLIST
		capture drop `droplist'
		* These are gone now. Clear the list so it is not dropped again below, when a name
		* such as hh could be read as an abbreviation of an ID such as hhid
		local droplist
		
		* Create a local to grab the id variables
		local idlist
		* They are the columns before the assertion. Drop any others, such as notes added by the user
		local beforeassertion 1
		foreach v of varlist * {
			if "`v'" == "_al_assertion_syntax" local beforeassertion 0
			if strpos("`v'","_al_") == 0 & `beforeassertion' == 1 local idlist `idlist' `v' 
			if strpos("`v'","_al_") == 0 & `beforeassertion' == 0 drop `v'
		}
		* If assertlist was run without IDLIST, the row number identifies the row
		if "`idlist'" == "" local idlist _al_obs_number
		
		* Try to destring the numeric variables
		* IDs keep the type they have in the sheet, so string IDs such as 0003 stay strings
		foreach v in _al_check_sequence _al_num_var_checked {
			destring `v', replace
		}
		
		if "`droplist'"=="" local droplist _al_original_* _al_var_type_*	
		
		************************************************************************
		* Drop any rows that are missing all variables
		local dropall
		gen long _al_excelrow = _n + 1
		foreach v of varlist * {
			if "`v'" != "_al_excelrow" local dropall `dropall' missing(`v') &
		}
		
		local dropall = substr("`dropall'",1,length("`dropall'")-2)
		drop if `dropall'
		
		************************************************************************
		
		* drop any rows that have a corrected value but do not include an identifying variable or variable name
		
		* Determine if they have any corrective values
		local corrected_vars
		local c 0
		foreach var of varlist _al_correct_var_* {
			local corrected_vars `corrected_vars' !missing(`var') |
			local ++c
			replace _al_num_var_checked = `c' if !missing(`var')
		}
		
		
		local corrected_vars = substr("`corrected_vars'",1,length("`corrected_vars'")-2)
		gen have_corrected_value = `corrected_vars'
		
		
		* Determine if do not have an id
		local corrected_vars
		foreach var in `idlist' {
			local corrected_vars `corrected_vars' missing(`var') &
		}
		
		local corrected_vars = substr("`corrected_vars'",1,length("`corrected_vars'")-2)
		gen no_id = `corrected_vars' //if have_corrected_value == 1
		
		
		* Determine if they do not have the variable name that should be corrected
		local corrected_vars
		forvalues var = 1/`c' {
			local corrected_vars `corrected_vars' (missing(_al_var_`var') & !missing(_al_correct_var_`var')) |
		}
		
		local corrected_vars = substr("`corrected_vars'",1,length("`corrected_vars'")-2)
		gen no_var = `corrected_vars' //if have_corrected_value == 1

		* Now we can put them into different categories
		* 0 no corrected value
		* 1 have all the required variables
		* 2 row added by the user, have all the required variables
		* 3 missing id 
		* 4 missing var
		* 5 missing id and var

		gen status = 0 if have_corrected_value == 0
		replace status = 1 if have_corrected_value == 1
		replace status = 2 if missing(_al_check_sequence)
		replace status = 3 if no_id == 1 & no_var != 1
		replace status = 4 if no_var == 1  & no_id != 1
		replace status = 5 if no_id == 1 & no_var == 1
		label define status 0 "No Corrections" 1 " " 2 "* Not part of original assertion but have all required variables to make replacements" 3 "* Not part of original assertion: Missing ID variable" 4 "* Not part of original assertion: Missing variable name" 5 "* Not part of original assertion: Missing both ID and variable name", replace
		label value status status	
		
		gen make_corrections = inlist(status,1,2)
		label define make_corrections 0 "Cannot make corrections" 1 "Make corrections"
		label value make_corrections make_corrections
		
		* Replace the var name with <ADD VAR NAME HERE> if missing but has corrected value
		forvalues i = 1/`c' {
			replace _al_var_`i' = "<ADD VAR NAME HERE>" if missing(_al_var_`i') & !missing(_al_correct_var_`i') & inlist(status,4,5)
		}
		
		* Replace the ID list with <ADD ID VALUE HERE> if missing but has corrected value
		foreach v in `idlist' {
			if "`=substr("`:type `v''",1,3)'"=="str"  replace `v' = "<ADD ID VALUE HERE>" if missing(`v') & inlist(status,3,5)
		}
				
		drop have_corrected_value no_id no_var
		
		* Look up missing value types and convert dates
		assertlist_replace_dates, num(`c') dataset1(`dataset1')
		
		* A correction and the entry OK or UNABLE contradict each other, so do not use the correction
		tostring _al_entry, replace
		gen _al_code = ustrupper(ustrtrim(_al_entry))
		replace _al_code = "" if _al_code == "."
		forvalues i = 1/`c' {
			replace _al_reason_`i' = "This row has a correction and the entry " + _al_code + ". Remove one of them, or remove the * from the statement below." ///
				if inlist(_al_code,"OK","UNABLE") & !missing(_al_correct_var_`i') & _al_reason_`i' == ""
		}
		
		* Run subprogram to populate replace statements in dataset and excel file
		assertlist_pop_replace_statement, idlist(`idlist') //sheet(`sheet') excel(`excel') 
	
		* Drop variables not needed
		capture drop `droplist'
				
		* Drop if line does not contain a replace statement 
		gen num_vars=0
		qui summarize _al_num_var_checked
		forvalues i = 1/`=r(max)' {
			tostring _al_num_var_checked, replace
			replace num_vars = num_vars + 1 if !missing(_al_correct_var_`i')
		}
		
		drop if num_vars == 0
		drop num_vars
		
		* sort the local idlist to be in alphabetical order
		local idlist : list sort idlist
		
		* Create variable to show `if clause' 
		gen tif = ""
		forvalues i = 1/`=_N' {
			foreach id in `idlist' {
				if "`=substr("`:type `id''",1,3)'"=="str" ///
					replace tif = tif + " " + "`id'" + " " + "--" + strtrim(`: char `id'[al_code]'[`i']) + "--" in `i'
				else {
					assertlist_replace_exact `id'[`i']
					replace tif = tif + " " + "`id'" + " " + "`exact'" in `i'
				}
			}
				
			* add a . if string value and missing
			replace tif = subinstr(tif,"----","--.--",.) in `i'
			replace tif = strtrim(tif) in `i'
		
			forvalues n = 1/`=_al_num_var_checked[`i']' {
				local tifvar `=_al_var_`n'[`i']' 
				
				* status is for the whole row. If another variable in the row has no name,
				* that must not stop the correction for this variable
				local st = status[`i']
				if inlist(`st',4,5) & _al_var_`n'[`i'] != "<ADD VAR NAME HERE>" {
					if `st' == 5 local st 3
					else local st = cond(missing(_al_check_sequence[`i']),2,1)
				}

				* A value that cannot be used is commented out, with the reason
				local comment : label status `st'
				local ok = inlist(`st',1,2)
				* The post file holds 2045 characters
				if strlen(_al_replace_var_`n'[`i'] + idlist[`i'] + tif[`i']) > 2040 replace _al_reason_`n' = "This text is too long for the program, so it is not complete here." in `i'
				if _al_reason_`n'[`i'] != "" {
					local comment "* Not used: `=_al_reason_`n'[`i']'"
					local ok 0
				}

				* Excel may have removed zeros from the beginning
				if `ok' == 1 & missing(_al_check_sequence[`i']) & _al_idnumber[`i'] != "" ///
					local comment "* Check: Excel stored a number for `=_al_idnumber[`i']'. If it should begin with 0, type it again as text."
				if `ok' == 1 & _al_check_`n'[`i'] != "" local comment "`=_al_check_`n'[`i']'"

				if `"`=_al_replace_var_`n'[`i']'"' != "" ///
					post al_post_handle (`"`sheet'"') (`sheetnum') (`i') (`n') (`"`tifvar' `=tif[`i']'"') ///
					(`"`=_al_replace_var_`n'[`i']' `=tif[`i']'"') (`"`=_al_assertion_syntax[`i']'"') ///
					(`"`=_al_tag[`i']'"') (`"`=_al_replace_var_`n'[`i']'`=idlist[`i']'"') (`"`=_al_var_`n'[`i']'"') (`"`comment'"') (`"`: label make_corrections `ok''"') (_al_excelrow[`i'])
			}
		}
	}
	
end	

********************************************************************************
********************************************************************************
******					Populate Replace Statement						   *****
********************************************************************************
********************************************************************************
program assertlist_pop_replace_statement

	syntax , idlist(varlist) //sheet(string asis) excel(string asis) 
	
	qui {
	
		* Write text IDs so that Stata reads them correctly
		local k 0
		foreach id in `idlist' {
			local ++k
			if "`=substr("`:type `id''",1,3)'"=="str" {
				assertlist_replace_quote `id' _al_code_`k'
				char `id'[al_code] _al_code_`k'
			}
		}

		* Create a variable for the "if" portion of the replace statement
		gen idlist="if "
		forvalues i = 1/`=_N' {
			foreach id in `idlist' {
				if "`=substr("`:type `id''",1,3)'"=="str" replace idlist = idlist + " " + "`id'" + " == " + `: char `id'[al_code]'[`i'] + " &" in `i'
				else {
					assertlist_replace_exact `id'[`i']
					local idname `id'
					if "`id'" == "_al_obs_number" local idname _n
					* The cell is empty for ., .a and all other missing values, so find any of them
					if missing(`id'[`i']) 	replace idlist = idlist + " " + "missing(`idname')" + " &" in `i'
					else 					replace idlist = idlist + " " + "`idname'" + " == " + "`exact'" + " &" in `i'
				}
			}
			replace idlist = substr(idlist[`i'],1,length(idlist[`i'])-1) in `i'

		}
		replace idlist = strtrim(idlist)
		
		qui summarize _al_num_var_checked
		forvalues i = 1/`=r(max)' {
		    * Wipe out the values if !MISSING! used in correct value so the replace statement will make it missing
			if "`=substr("`:type _al_correct_var_`i''",1,3)'"=="str"{
			    qui count if _al_correct_var_`i' == "!MISSING!"
				if r(N) > 0 {
				    replace _al_correct_var_`i' = `""""' if _al_correct_var_`i' == "!MISSING!" &  substr(_al_var_type_`i',1,3) == "str"
					replace _al_correct_var_`i' = "." if _al_correct_var_`i' == "!MISSING!" &  substr(_al_var_type_`i',1,3) != "str"
				}
			}

		    gen _al_replace_var_`i'=""
			tempvar code
			assertlist_replace_quote _al_correct_var_`i' `code'

			* Write one replace statement for each corrected value
			* The corrected values are all text here, so only the type of the variable matters
			forvalues n = 1/`=_N' {
				if !missing(_al_correct_var_`i'[`n']) {
					* Variable being replaced is a String. The value `""""' was put there for !MISSING!
					if "`=substr(_al_var_type_`i'[`n'],1,3)'"=="str" & _al_correct_var_`i'[`n'] != `""""' {
						replace _al_replace_var_`i' = "replace `=_al_var_`i'[`n']' = " + `code'[`n'] + " " in `n'
					}
					else {
						* Variable being replaced is Numeric, or a String set to missing
						replace _al_replace_var_`i' = "replace `=_al_var_`i'[`n']' = " + subinstr(subinstr(_al_correct_var_`i'[`n'],char(10)," ",.),char(13)," ",.) + " " in `n'
					}
				}		
			}
			drop `code'
		}
	}
	
end

********************************************************************************
********************************************************************************
******				Read each corrected value by its own type			   *****
********************************************************************************
********************************************************************************
* import excel gives a column one type. If the column holds a date and other values,
* either the date or the other values are changed. So read the type of each cell.
* Each correction column becomes text. Two variables are added for each column:
* 	_al_cell_kind_#		d date, t date and time, h time without a date, n number, s text
* 	_al_cell_ms_#		date and time as a Stata %tc value
program assertlist_replace_cells

	syntax , EXCEL(string asis) SHEET(string asis)

	qui {
		* Import the sheet again as text. There a date is shown as a date and a number as a number
		tempname shown
		frame create `shown'
		frame `shown': import excel "`excel'.xlsx", sheet("`sheet'") firstrow clear allstring

		* Note the text IDs for which Excel stored a number
		gen _al_idnumber = ""
		local beforeassertion 1
		
		local col 0
		local k 0
		foreach v of varlist * {
			local ++col
			local label : var label `v'
			if inlist("`label'","_al_assertion_syntax","Assertion Syntax","Assertion Syntax That Failed") local beforeassertion 0
			if `beforeassertion' == 1 & "`=substr("`:type `v''",1,3)'" == "str" & substr("`v'",1,4) != "_al_" & ///
				!inlist("`label'","Assertion Sequence Number","Number of Variables Checked in Assertion","Observation Number in Dataset") {
				tempvar idkind idms idnum
				gen `idkind' = " "
				gen double `idms' = .
				gen double `idnum' = .
				mata: assertlist_replace_read("`excel'.xlsx", "`sheet'", `col', "`idkind'", "`idms'", "`idnum'", "`shown'")
				replace _al_idnumber = "`v'" if `idkind' == "n"
				drop `idkind' `idms' `idnum'
			}
			if strpos("`label'", "Blank Space") > 0 | strpos("`label'", "_al_correct") > 0 {
				local ++k
				tempvar text number numtext
				gen _al_cell_kind_`k' = ""
				gen double _al_cell_ms_`k' = .
				gen double `number' = .
				
				* Start with the imported value. It is used if Excel does not give the type of a cell
				if "`=substr("`:type `v''",1,3)'" == "str" {
					gen `text' = `v'
					replace _al_cell_kind_`k' = "s" if !missing(`v')
				}
				else {
					gen `text' = ""
					local fmt : format `v'
					if substr("`fmt'",1,3) == "%tc" 		replace _al_cell_ms_`k' = `v'
					else if substr("`fmt'",1,2) == "%t"		replace _al_cell_ms_`k' = cofd(`v')
					else									replace `number' = `v'
					replace _al_cell_kind_`k' = cond(mod(_al_cell_ms_`k',86400000) == 0, "d", "t") if !missing(_al_cell_ms_`k')
					replace _al_cell_kind_`k' = "n" if !missing(`number')
				}
				
				mata: assertlist_replace_read("`excel'.xlsx", "`sheet'", `col', "_al_cell_kind_`k'", "_al_cell_ms_`k'", "`number'", "`shown'")
				
				* A cell that holds only spaces is treated as empty
				replace _al_cell_kind_`k' = "" if _al_cell_kind_`k' == "s" & ustrtrim(`text') == ""
				replace `text' = "" if ustrtrim(`text') == ""
				
				* Write numbers without rounding. This is the same rule as in assertlist_replace_exact
				gen `numtext' = string(`number', "%21.0g") if !missing(`number')
				foreach f in %16.0g %9.0g {
					replace `numtext' = string(`number', "`f'") if !missing(`number') & real(string(`number', "`f'")) == `number'
				}
				replace `text' = "!MISSING!" if strupper(strtrim(`text')) == "!MISSING!" & _al_cell_kind_`k' == "s"
				replace `text' = `numtext' if _al_cell_kind_`k' == "n"
				replace `text' = string(_al_cell_ms_`k',"%tcDDmonCCYY") if _al_cell_kind_`k' == "d"
				replace `text' = string(_al_cell_ms_`k',"%tcDDmonCCYY_HH:MM:SS") if _al_cell_kind_`k' == "t"
				replace `text' = string(_al_cell_ms_`k',"%tcHH:MM:SS") if _al_cell_kind_`k' == "h"
				
				label var `text' "`label'"
				order `text', before(`v')
				drop `v' `number' `numtext'
				rename `text' `v'
			}
		}
		frame drop `shown'
	}

end

********************************************************************************
********************************************************************************
******		Look up missing value types and convert dates to numbers	   *****
********************************************************************************
********************************************************************************
* If a row added by the user has no value type, it comes from DATASET1. Without the type,
* a correction to a string variable would be written without quotation marks.
*
* The unit of the variable (days or milliseconds) comes from its format in DATASET1. If
* DATASET1 is not specified, it comes from the way assertlist wrote the original value.
* _al_reason_# says why a corrected value cannot be used. _al_check_# is a note for the user.
program assertlist_replace_dates

	syntax , NUM(int) [DATASET1(string asis)]
	
	qui {
		tempname lookup ms
		frame create `lookup'
		if "`dataset1'" != "" capture frame `lookup': use in 1 using "`dataset1'.dta"
		* Names of variables can be checked only if DATASET1 was opened
		frame `lookup': local opened = c(k) > 0
		
		forvalues i = 1/`num' {
			gen _al_reason_`i' = ""
			gen _al_check_`i' = ""
			forvalues n = 1/`=_N' {
				if !missing(_al_correct_var_`i'[`n']) {
				
					local varname `=_al_var_`i'[`n']'
					local vartype
					local varfmt
					frame `lookup' {
						capture local vartype : type `varname'
						capture local varfmt : format `varname'
						capture confirm variable `varname', exact
						local found = _rc == 0
					}
					if missing(_al_var_type_`i'[`n']) replace _al_var_type_`i' = "`vartype'" in `n'
					local vartype `=_al_var_type_`i'[`n']'
					
					* Find the unit: d days, c or C milliseconds, other (months, quarters...), none
					local unit unknown
					if "`varfmt'" != "" {
						local unit none
						if regexm("`varfmt'","^%-?t[^dcC]")	local unit other
						if regexm("`varfmt'","^%-?t?d")		local unit d
						if regexm("`varfmt'","^%-?tc")		local unit c
						if regexm("`varfmt'","^%-?tC")		local unit C
					}
					else {
						capture confirm string variable _al_original_var_`i'
						if _rc != 0 {
							if !missing(_al_original_var_`i'[`n']) local unit none
						}
						else if !missing(_al_original_var_`i'[`n']) {
							local unit none
							if ustrregexm(_al_original_var_`i'[`n'],"^\d{4}[mqwh]\d+$") 							local unit other
							if ustrregexm(_al_original_var_`i'[`n'],"^\d\d/[A-Z][a-z][a-z]/\d{4}$") 					local unit d
							if ustrregexm(_al_original_var_`i'[`n'],"^\d\d/[A-Z][a-z][a-z]/\d{4} \d\d:\d\d:\d\d$") 	local unit c
						}
					}
					
					local kind `=_al_cell_kind_`i'[`n']'
					scalar `ms' = _al_cell_ms_`i'[`n']
					local reason
					
					if substr("`vartype'",1,3) == "str" {
						if inlist("`kind'","d","t","h") local reason Excel stored this value as a date, but the variable holds text. Format the cell as text and type it again.
						if "`kind'" == "n" replace _al_check_`i' = "* Check: Excel stored this value as a number. If it should begin with 0, type it again as text." in `n'
					}
					else {
						if "`kind'" == "h" local reason A time was typed without a date.
						
						* A date typed as text is clear if the month is in letters
						* If it is all numbers it is not clear, and Stata would divide
						if "`kind'" == "s" {
							if ustrregexm(_al_correct_var_`i'[`n'],"^\s*\d{1,2}[-/ ]?[A-Za-z]{3,9}[-/ ]?\d{4}\s*$") {
								scalar `ms' = cofd(date(_al_correct_var_`i'[`n'],"DMY"))
								if !missing(`ms') local kind d
							}
							if ustrregexm(_al_correct_var_`i'[`n'],"^\s*\d{1,2}[-/ ]?[A-Za-z]{3,9}[-/ ]?\d{4} +\d{1,2}:\d\d(:\d\d)?\s*$") {
								local mask DMYhm
								if ustrregexm(_al_correct_var_`i'[`n'],":\d\d:") local mask DMYhms
								scalar `ms' = clock(_al_correct_var_`i'[`n'],"`mask'")
								if !missing(`ms') local kind t
							}
							if ustrregexm(_al_correct_var_`i'[`n'],"^\s*\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}\s*$") {
								local reason This looks like a date typed as text. Type it with the month in letters, such as 06/Jan/2025.
							}
						}
						if inlist("`kind'","d","t") {
							if "`unit'" == "d" & "`kind'" == "t" {
								local reason A date with a time was typed, but the variable holds only a date.
							}
							else if "`unit'" == "other" {
								local reason A date was typed, but the variable does not count days. Type the number that Stata uses.
							}
							else if "`unit'" == "none" {
								local reason Excel stored this value as a date, but the variable does not have a date format. Type the value again as a number.
							}
							else if "`unit'" == "unknown" & "`kind'" == "d" & "`vartype'" == "double" {
								local reason The variable may hold a date, or a date with a time. Specify DATASET1 so the program can look it up.
							}
							else {
								if "`unit'" == "C" 											scalar `ms' = Cofc(`ms')
								else if "`unit'" == "d" | ("`kind'" == "d" & "`unit'" != "c") 	scalar `ms' = dofc(`ms')
								replace _al_correct_var_`i' = strtrim(string(`ms',"%21.0f")) in `n'
							}
						}
					}
					* Other text cannot be used for a numeric variable. Text with a parenthesis is
					* left as it is, because it may be a function such as td(06jan2025)
					if "`reason'" == "" & "`vartype'" != "" & substr("`vartype'",1,3) != "str" & "`kind'" == "s" {
						local typed = strtrim(_al_correct_var_`i'[`n'])
						if missing(real(`"`macval(typed)'"')) & strpos(`"`macval(typed)'"',"(") == 0 & ///
							!regexm(`"`macval(typed)'"',"^\.[a-z]?$") & `"`macval(typed)'"' != "!MISSING!" ///
							local reason This is not a number, but the variable is numeric.
					}
					if `opened' == 1 & `found' == 0 & _al_var_`i'[`n'] != "<ADD VAR NAME HERE>" ///
						local reason DATASET1 has no variable with this name.
					if "`reason'" != "" replace _al_reason_`i' = "`reason'" in `n'
				}
			}
		}
		frame drop `lookup'
	}

end

********************************************************************************
********************************************************************************
******				Write text so that Stata reads it correctly			   *****
********************************************************************************
********************************************************************************
* Quotation marks, ` and $ have a special meaning inside a .do file, and a line break would end
* the statement, so write them as char().
* For example, 6" pipe is written as "6" + char(34) + " pipe"
program assertlist_replace_quote

	args old new
	
	local q char(34)
	gen `new' = subinstr(`old', char(34), char(1), .)
	replace `new' = subinstr(`new', char(96), `q' + " + char(96) + " + `q', .)
	replace `new' = subinstr(`new', char(36), `q' + " + char(36) + " + `q', .)
	replace `new' = subinstr(`new', char(10), `q' + " + char(10) + " + `q', .)
	replace `new' = subinstr(`new', char(13), `q' + " + char(13) + " + `q', .)
	replace `new' = subinstr(`new', char(1),  `q' + " + char(34) + " + `q', .)
	replace `new' = `q' + `new' + `q'

end

********************************************************************************
********************************************************************************
******					Write a number without rounding					   *****
********************************************************************************
********************************************************************************
* Puts the number in local `exact' in the calling program, using the shortest
* format that gives back the same value. string() alone rounds at 8 digits.
program assertlist_replace_exact

	tempname x
	scalar `x' = `0'
	foreach f in %9.0g %16.0g %21.0g {
		local exact = string(`x', "`f'")
		if real("`exact'") == `x' continue, break
	}
	c_local exact `exact'

end

********************************************************************************
********************************************************************************
******					Identify conflicting replace statement	 		  *****
********************************************************************************
********************************************************************************
program define assertlist_replace_conflict

	syntax , FIXDATA(string asis)

	noi di as text "Identifying conflicting and duplicate values..."

	qui  {
		* Bring in the `fix' dataset created in post file
		use "`fixdata'", clear
		compress
		
		* If there are entries but no corrected values, there is nothing to compare
		if _N == 0 {
			foreach v in tifn trifn conflict num_conflict duplicate {
				gen `v' = .
			}
			gen checknote = ""
			save "`fixdata'", replace
			exit
		}
		
		* Create count of each `if clause' and replace statement
		bysort tif: gen tifn=_N if corrections == "Make corrections"
		bysort tif trif: gen trifn=_N if corrections == "Make corrections"
		
		* Create variable to show if there is a conflict between replace values
		gen conflict= tifn!=trifn if corrections == "Make corrections"
		
		* Create variable to show the number of conflicts
		bysort tif: gen num_conflict=_n if conflict==1 & corrections == "Make corrections"
		
		* Create variable to show if duplicate
		gen duplicate=tifn==trifn if tifn > 1 & corrections == "Make corrections"
		
		* The comment about duplicates and conflicts takes the place of any other, so keep the note Check
		gen checknote = comment if strpos(comment,"* Check:") == 1 & (duplicate == 1 | conflict == 1)
		
		*gen comment=""
		forvalues i = 1/`=_N' {
			replace comment = "* Duplicate: Replace statement shows up `=tifn[`i']' times in file." if duplicate==1  in `i'
			replace comment = "* Conflict: Replace statement shows up `=tifn[`i']' times, with 2+ replacement values." if conflict==1 	  in `i'
		}
		save "`fixdata'", replace		
	}	
end

********************************************************************************
********************************************************************************
******						Open .DO file						 		  *****
********************************************************************************
********************************************************************************
program define assertlist_replace_open

syntax , EXCEL(string asis) [ DOfile(string asis) COMMENTS(string asis) ///
							DATE(string asis) REVIEWER(string asis) ///
							DATASET1(string asis) DATASET2(string asis) COUNTS(string asis) ]
							
							
	noi di as text "Creating `dofile'.do file..."

	* Set local with file name
	local files replacement
								
	* Open .DO file
	capture file close replacement
	file open replacement using "`dofile'.do", text write replace
	file write replacement "********************************************************************************" _n
	file write replacement "********************************************************************************" _n
	file write replacement "* This program was automatically written by the assertlist_replace command." _n
	file write replacement " " _n
	file write replacement "* This program will be used to run the replace commands from" _n


	qui {
		* Write header with excel information
		file write replacement "* `excel'.xlsx fix tabs." _n
		file write replacement "* .DO File created on $S_DATE" _n
		file write replacement " " _n
		
		* These go in comments, too
		foreach v in date reviewer comments {
			mata: st_local("`v'", assertlist_replace_safe(st_local("`v'")))
		}
		
		* Add Date and Reviewer if provided
		if `"`date'"' != "" | `"`reviewer'"'!="" 	file write replacement "* These changes were reviewed: " _n
		if `"`date'"'!="" 						file write replacement `"* On Date: `date'"' _n
		if `"`reviewer'"'!=""						file write replacement `"* By: `reviewer'"' _n
		
		file write replacement " " _n
		
		* Warn if any statement finds its row by row number
		count if strpos(replacement, " _n == ") > 0
		if r(N) > 0 {
			file write replacement "* NOTE: Statements with _n find the row by its number, because IDLIST was not specified." _n
			file write replacement "* The dataset opened below must have the same rows in the same order as when assertlist ran." _n
			file write replacement " " _n
		}
		
		* Now add code to open a dataset and save as new name if provided
		file write replacement "* Open original Dataset provided:" _n
		if "`dataset1'"!="" file write replacement `"use "`dataset1'", clear"' _n
		if "`dataset1'"=="" file write replacement `"use "ADD DATASET NAME HERE", clear"' _n
		file write replacement " " _n
		
		* Save file as new name
		file write replacement "* Save dataset with new name to preserve original values" _n
		
		* If a new name is not provided, set as default value
		if "`dataset2'" == "" local dataset2 dataset_with_replaced_values
		
		file write replacement `"save "`dataset2'", replace "' _n
		file write replacement " " _n
	
		* Add the comments if provided
		if `"`comments'"'!="" 	{
			* Set quotation marks aside while the comments are split into lines
			local comments = subinstr(`"`comments'"',char(34),char(1),.)
			local c `=wordcount("`comments'")'
		
			* split up the comments so that they are not too long in the .DO file
			
			tokenize "`comments'"
			forvalues i = 1(10)`c' {
					local comments`i'
				forvalues n = `i'/`=`i'+9' {
					local comments`i' `comments`i'' ``n''  
				}
				
				local comments`i' = subinstr("`comments`i''",char(1),char(34),.)
				if `i'==1 	file write replacement `"* Additional Comments: `comments1'"' _n
				else 		file write replacement `"* `comments`i''"' _n
			}
		}
			
		* Add the number of rows by the result of the review
		file write replacement " " _n
		assertlist_replace_show file `counts'
		
		* Add comments regarding conflicts at top of file
		qui count if num_conflict==1			
		local c `=r(N)'
		
		if `c'>0 {
			file write replacement " " _n
			file write replacement "********************************************************************************" _n
			file write replacement "********************************************************************************" _n
			file write replacement "* IMPORTANT NOTE TO USER: " _n 
			
			if `c' == 1 file write replacement "* There is `c' set of conflicting replace statements at the bottom of this .do file." _n
			else file write replacement "* There are `c' sets of conflicting replace statements at the bottom of this .do file." _n
			
			* grab count of all those that could not be replaced. Each has its own reason in the file
			qui count if missing(tifn)
			local no_corrections = r(N)
			if `no_corrections' > 0 {
				if `no_corrections' == 1 file write replacement "* There is 1 corrected value that could not be used. It is commented out, with the reason." _n
				else file write replacement "* There are `no_corrections' corrected values that could not be used. They are commented out, with the reason." _n
				file write replacement " " _n
			}
			file write replacement "* Review each line and uncomment the replace statement with the correct value." _n
			
		}
		
								
		file write replacement " " _n
		
		* Pass through the number of conflicts
		c_local c `c'
	}
end

********************************************************************************
********************************************************************************
******					Put Replace statements in output				   *****
********************************************************************************
********************************************************************************
program assertlist_replace_commands

	syntax , NUM(string asis) FIXDATA(string asis) REVIEWS(string asis)

	noi di as text "Put replace statement in .DO file..."

	qui {
	
		* Create variable with dofile order
		gen dofile=string(sheetnum) + "_" + string(row) + "_" + string(varnum) 
		
		* Put in order by sheet, row and variable. This is text order, so row 10 comes before row 2
		sort dofile, stable
		save, replace
		
		* First send out non-conflicting replace statements
		keep if conflict!=1
		
		* Put each replace statement out by sheet
		levelsof sheetnum, local(sh)
		foreach s in `sh' {
			preserve
			
			keep if sheetnum==`s'
			file write replacement "********************************************************************************" _n
			file write replacement "********************************************************************************" _n
			file write replacement " " _n
			file write replacement "* These replace statements are from sheet `=sheet[1]':" _n
			file write replacement " " _n
			
			* And By assertion
			levelsof assertion, local(g) missing
			tempfile data
			save "`data'", replace
			foreach v in `g' {
				use "`data'", clear
				
				keep if assertion==`"`v'"'
				sort corrections comment
				qui count if missing(assertion) &  corrections == "Cannot make corrections" 
				local no = `r(N)'
				if `no' > 0 {
					file write replacement "********************************************************************************" _n
					if `no' == 1 file write replacement "* 1 corrected value in a row added by hand could not be used: " _n		
					else file write replacement "* `no' corrected values in rows added by hand could not be used: " _n		
					file write replacement " " _n
				}
				
				local tag 
				if !inlist("`=tag[1]'","",".")  local tag / Tag: `=tag[1]'
				
				qui count 
				if `=r(N)' > 0 {
					if !missing(assertion) file write replacement "* Replacements made because:" _n
					if !missing(assertion) file write replacement `"* Failed assertion: `=assertion[1]' `tag'  "' _n
									
					forvalues i = 1/`=_N' {
						if "`=comment[`i']'"!="" file write replacement `"`=comment[`i']'"' _n
						if checknote[`i'] != "" file write replacement (checknote[`i']) _n
						if note[`i'] != "" file write replacement (note[`i']) _n
						if "`=corrections[`i']'"!="Cannot make corrections" & missing(assertion) file write replacement "* Replacements made because: <ADD REASON HERE>" _n
						assertlist_replace_note `i' "* Note: "
						if "`=corrections[`i']'"!="Cannot make corrections" file write replacement `"`=replacement[`i']'"' _n
						if "`=corrections[`i']'"=="Cannot make corrections" file write replacement `"* `=replacement[`i']'"' _n
		
						file write replacement " " _n	
					}
				}
			}
			
			restore
		}

		* List the rows that were reviewed and have no correction
		assertlist_replace_comments, reviews(`reviews')
		
		* Now write out all the conflicts
		if `num'>=1 {
			use "`fixdata'", clear
			keep if conflict==1
			file write replacement "********************************************************************************" _n
			file write replacement "********************************************************************************" _n
			file write replacement "********************************************************************************" _n
			file write replacement "* This section contains conflicting replace statements." _n
			file write replacement "* Review each line and uncomment the statement with the correct value." _n
			
			* Create variable to show which conflict group they are a part of
			egen cgroup=group(tif conflict) if conflict==1
		
			* Put out conflicting replace statements by `if clause' and varname
			forvalues i = 1/`num' {
				preserve
				keep if conflict==1 & cgroup==`i'			
				file write replacement "********************************************************************************" _n
				file write replacement "* Conflict #`i' - `=tifn[1]' Lines " _n
				forvalues n = 1/`=tifn[1]' {
					file write replacement "* Line `n' " _n
					file write replacement `"* Sheet: `=sheet[`n']'     Row:`=excelrow[`n']'     Variable Number:`=varnum[`n']'     Varname: `=varname[`n']'"' _n
					file write replacement `"* Assertion: `=assertion[`n']' 	Tag: `=tag[`n']'	"' _n
					if checknote[`n'] != "" file write replacement (checknote[`n']) _n
					assertlist_replace_note `n' "* Note: "
					file write replacement `"* `=replacement[`n']'"' _n
					file write replacement " " _n
				}
				file write replacement "********************************************************************************" _n
				file write replacement " " _n
				file write replacement " " _n
				restore
			}
		}
	}	
end

********************************************************************************
********************************************************************************
******			Read the results of the review on one sheet				   *****
********************************************************************************
********************************************************************************
* Adds one observation to the frame REVIEWS for each row of the sheet:
* 	hascolumn	1 if the sheet has the column for the result of a review
* 	byhand		1 if the row was added by the user
* 	ncorrected	number of corrected values that were typed
* 	entry		what was typed as the result of the review
* 	code		OK, UNABLE, OTHER (anything else) or empty
* 	ids			the ID values, written as a condition
* 	values		the CHECKLIST variables and their current values
* 	remark		what was typed in a column named Note or Notes
* The text is for comments in the .do file
program assertlist_replace_reviews

	syntax , EXCEL(string asis) SHEET(string asis) SHEETNUM(int) REVIEWS(string asis)
	
	qui {
		tempname work shown
		frame create `shown'
		frame `shown': import excel "`excel'.xlsx", sheet("`sheet'") firstrow clear allstring
		
		frame create `work'
		frame `work' {
			import excel "`excel'.xlsx", sheet("`sheet'") firstrow clear
			
			* Read each column as text. All are read at once, because opening the file for each one is slow
			local k = c(k)
			local texts
			forvalues col = 1/`k' {
				tempvar text`col'
				gen strL `text`col'' = ""
				local texts `texts' `text`col''
			}
			mata: assertlist_replace_text("`excel'.xlsx", "`sheet'", "`texts'", "`shown'")
			
			* Find the columns
			foreach v in seq obs syntax tag entry {
				gen strL _al_x_`v' = ""
			}
			gen strL _al_x_ids = ""
			gen strL _al_x_values = ""
			gen strL _al_x_remark = ""
			gen byte _al_x_n = 0
			local hascolumn 0
			local aftercorrections 0
			local beforeassertion 1
			local col 0
			tempvar short
			gen strL `short' = ""
			foreach v of varlist * {
				local ++col
				if `col' > `k' continue, break
				local label : var label `v'
				local text `text`col''
				
				local use
				if inlist("`label'","_al_check_sequence","Assertion Sequence Number") 			local use seq
				if inlist("`label'","_al_obs_number","Observation Number in Dataset") 			local use obs
				if inlist("`label'","_al_tag","User Specified Additional Information") 			local use tag
				if inlist("`label'","_al_assertion_syntax","Assertion Syntax","Assertion Syntax That Failed") {
					local use syntax
					local beforeassertion 0
				}
				if strpos("`label'","_al_review_") == 1 | strpos("`label'","If Not Corrected: ") == 1 {
					local use entry
					local hascolumn 1
				}
				if "`use'" != "" replace _al_x_`use' = ustrtrim(`text')
				
				* An ID variable. An empty cell is a missing value
				else if `beforeassertion' == 1 & !inlist("`label'","_al_num_var_checked","Number of Variables Checked in Assertion") {
					local q
					if substr("`: type `v''",1,3) == "str" local q char(34) +
					local q2 = cond("`q'" == "", "", "+ char(34)")
					replace _al_x_ids = _al_x_ids + cond(_al_x_ids == "", "", " & ") + ///
						cond(`text' == "", "missing(`v')", "`v' == " + `q' `text' `q2')
				}
				
				* The four columns of a CHECKLIST variable: name, type, current value, correction
				if strpos("`label'","_al_var_type_") == 1 | strpos("`label'","Value type of Variable") == 1 		local type `text'
				else if strpos("`label'","_al_var_") == 1 | strpos("`label'","Name of Variable") == 1 			local name `text'
				if strpos("`label'","_al_original_var_") == 1 | strpos("`label'","Current Value of Variable") == 1 {
					replace `short' = `text'
					if "`type'" != "" mata: assertlist_replace_short("`short'", "`type'")
					replace _al_x_values = _al_x_values + cond(_al_x_values == "", "", ", ") + `name' + ///
						cond(`text' == "", " is missing", " = " + cond(substr(`type',1,3) == "str", char(34) + `text' + char(34), `short')) if `name' != ""
				}
				if strpos("`label'","_al_correct_var_") == 1 | strpos("`label'","Blank Space") == 1 {
					replace _al_x_n = _al_x_n + (ustrtrim(`text') != "")
					local aftercorrections 1
				}
				
				* A column for notes, to the right of the columns that assertlist made
				if `aftercorrections' == 1 & inlist(lower(strtrim(`"`label'"')),"note","notes") ///
					replace _al_x_remark = _al_x_remark + cond(_al_x_remark == "" | ustrtrim(`text') == "", "", " / ") + ustrtrim(`text')
			}
			
			gen _al_x_code = cond(inlist(ustrupper(_al_x_entry),"OK","UNABLE"), ustrupper(_al_x_entry), cond(_al_x_entry == "", "", "OTHER"))
			replace _al_x_ids = "_n == " + _al_x_obs if _al_x_ids == ""
			
			* The text goes in comments, so nothing in it may end the comment or hide the lines below it
			foreach v in entry ids syntax tag values remark {
				mata: assertlist_replace_clean("_al_x_`v'")
			}
			
			forvalues i = 1/`=_N' {
				if _al_x_seq[`i'] != "" | _al_x_n[`i'] > 0 | _al_x_code[`i'] != "" ///
					frame post `reviews' ("`sheet'") (`sheetnum') (`i'+1) (`hascolumn') (_al_x_seq[`i'] == "") (_al_x_n[`i']) ///
						(_al_x_entry[`i']) (_al_x_code[`i']) (_al_x_ids[`i']) (_al_x_syntax[`i']) (_al_x_tag[`i']) (_al_x_values[`i']) (_al_x_remark[`i'])
			}
		}
		frame drop `work'
		frame drop `shown'
	}

end

********************************************************************************
********************************************************************************
******				Count the rows by the result of the review			   *****
********************************************************************************
********************************************************************************
* Each row that assertlist wrote is in one group, so the groups add up to all of those rows:
* 	1 corrected			every corrected value in the row is used, and there is no other entry
* 	2 confirmed			the entry OK
* 	3 not checked		the entry UNABLE
* 	4 not reviewed		no entry and no corrected value
* 	5 needs attention	another entry, or a corrected value that is not used
* Leaves FIXDATA in memory
program assertlist_replace_count

	syntax , FIXDATA(string asis) REVIEWS(string asis)
	
	qui {
		* Number of corrected values in each row that are used
		use "`fixdata'", clear
		tempfile used
		if _N > 0 {
			gen byte nused = corrections == "Make corrections" & conflict != 1
			collapse (sum) nused, by(sheetnum excelrow)
		}
		else {
			gen nused = .
			keep sheetnum excelrow nused
		}
		save `used'
		
		frame `reviews' {
			merge 1:1 sheetnum excelrow using `used', keep(master match) nogenerate
			replace nused = 0 if missing(nused)
			sort sheetnum excelrow
			gen byte result = 4
			replace result = 2 if code == "OK"
			replace result = 3 if code == "UNABLE"
			replace result = 1 if nused > 0
			replace result = 5 if code == "OTHER" | ncorrected > nused
			
			local counts
			forvalues i = 1/5 {
				count if result == `i' & byhand == 0
				local counts `counts' `r(N)'
			}
			count if byhand == 1
			local counts `counts' `r(N)'
			
			* Sheets made before assertlist 2.29
			levelsof sheetnum if hascolumn == 0, local(old)
			local counts `counts' `=wordcount("`old'")'
			
			count if code == "OTHER"
			local other = r(N)
		}
		
		* An entry that is not OK or UNABLE is reported beside the corrected value of its row
		use "`fixdata'", clear
		gen strL note = ""
		gen strL remark = ""
		if _N > 0 {
			tempvar link
			frlink m:1 sheetnum excelrow, frame(`reviews') generate(`link')
			frget _al_code = code _al_entry = entry _al_remark = remark, from(`link')
			replace note = "* Check: The entry " + char(34) + _al_entry + char(34) + " is not OK or UNABLE. The correction is used." ///
				if _al_code == "OTHER" & corrections == "Make corrections" & conflict != 1
			replace remark = _al_remark
			drop `link' _al_code _al_entry _al_remark
		}
		save "`fixdata'", replace
		
		if `other' == 1 noi di as error "1 entry is not OK or UNABLE. It does not count as a review. Look for it in the .do file."
		if `other' > 1 	noi di as error "`other' entries are not OK or UNABLE. They do not count as reviews. Look for them in the .do file."
		noi assertlist_replace_show window `counts'
	}
	c_local counts `counts'

end

********************************************************************************
********************************************************************************
******		Show the counts in the Results window or write them in the file	   *****
********************************************************************************
********************************************************************************
program assertlist_replace_show

	args where corrected confirmed unable notreviewed attention byhand old
	
	local line1 Rows on the fix tabs, by the result of the review:
	local line2 "  Corrected: `corrected'"
	local line3 "  Confirmed against the source record (OK): `confirmed'"
	local line4 "  Source record could not be checked (UNABLE): `unable'"
	local line5 "  Not reviewed: `notreviewed'"
	if `attention' > 0 	local line6 "  Needs attention: `attention'"
	if `byhand' > 0 	local line7 "  Rows added by hand: `byhand'"
	if `old' == 1 		local line8 1 fix tab has no column for the result of a review. Rows there without a correction count as not reviewed.
	if `old' > 1 		local line8 `old' fix tabs have no column for the result of a review. Rows there without a correction count as not reviewed.
	
	forvalues i = 1/8 {
		if "`line`i''" == "" continue
		if "`where'" == "file" 	file write replacement "* `line`i''" _n
		else 					di as text "`line`i''"
	}

end

********************************************************************************
********************************************************************************
******		List the rows that were reviewed and have no correction		   *****
********************************************************************************
********************************************************************************
program assertlist_replace_comments

	syntax , REVIEWS(string asis)
	
	qui frame `reviews' {
		* A row with a correction is with the replace statements, unless its entry has to be reported here
		gen byte listed = (ncorrected == 0 & code != "") | (code == "OTHER" & nused == 0)
		count if listed
		if r(N) > 0 {
			file write replacement "********************************************************************************" _n
			file write replacement "********************************************************************************" _n
			file write replacement " " _n
			file write replacement "* Results of the review, for rows without a correction that is used:" _n
			file write replacement " " _n
			forvalues i = 1/`=_N' {
				if listed[`i'] == 0 continue
				if code[`i'] == "OTHER" file write replacement ("* Not used: The entry " + char(34) + entry[`i'] + char(34) + " is not OK or UNABLE.") _n
				file write replacement ("* Sheet " + sheet[`i'] + ", row " + string(excelrow[`i'],"%12.0f") + ": " + ids[`i']) _n
				if assertion[`i'] != "" file write replacement ("*   Failed assertion: " + assertion[`i'] + cond(tag[`i'] == "", "", " / Tag: " + tag[`i'])) _n
				if code[`i'] == "OK" 		file write replacement "*   Entry: OK (confirmed against the source record)" _n
				if code[`i'] == "UNABLE" 	file write replacement "*   Entry: UNABLE (source record could not be checked)" _n
				if code[`i'] == "OTHER" 	file write replacement ("*   Entry: " + entry[`i']) _n
				if values[`i'] != "" 		file write replacement ("*   " + values[`i']) _n
				assertlist_replace_note `i' "*   Note: "
				file write replacement " " _n
			}
		}
	}

end

********************************************************************************
********************************************************************************
******						Write a note of the reviewer						 *****
********************************************************************************
********************************************************************************
* ROW is an observation of the data in memory, which has the note in REMARK. A long note is written
* on more than one line
program assertlist_replace_note

	args row prefix
	
	if remark[`row'] == "" exit
	mata: assertlist_replace_split(st_sdata(`row', "remark"), 100)
	forvalues j = 1/`pieces' {
		file write replacement ("`prefix'" + usubstr(remark[`row'],`start`j'',`length`j'')) _n
		local prefix "*     "
	}

end

********************************************************************************
********************************************************************************
******				Make text safe for a comment in a .do file			   *****
********************************************************************************
********************************************************************************
* In a line that begins with *, Stata still sees the marks that begin and end a comment, and
* three slashes continue the line on the next one. So put a space between the characters.
* The marks are written with char() here because Stata would see them in this program, too
version 16
mata:
string scalar assertlist_replace_safe(string scalar original)
{
	string scalar		text, slash, star
	real scalar			j

	slash = char(47)
	star = char(42)
	text = original
	for (j = 9; j <= 13; j++) text = subinstr(text, char(j), " ")
	text = subinstr(text, slash + star, slash + " " + star)
	text = subinstr(text, star + slash, star + " " + slash)
	while (strpos(text, slash * 3)) text = subinstr(text, slash * 3, slash + " " + slash + " " + slash)
	return(text)
}

// Where to divide a text into lines of up to WIDTH characters, at spaces if there are any.
// Leaves locals pieces, start1, length1, start2, length2, ...
void assertlist_replace_split(string scalar text, real scalar width)
{
	real scalar			start, length, k

	start = 1
	k = 0
	while (start <= ustrlen(text)) {
		length = ustrlen(text) - start + 1
		if (length > width) {
			length = ustrrpos(usubstr(text, start, width + 1), " ")
			if (length == 0) length = width
		}
		k++
		st_local("start" + strofreal(k), strofreal(start, "%12.0f"))
		st_local("length" + strofreal(k), strofreal(length, "%12.0f"))
		start = start + length
	}
	st_local("pieces", strofreal(k))
}

// The same for each observation of a string variable
void assertlist_replace_clean(string scalar name)
{
	string colvector	text
	real scalar			i

	text = st_sdata(., name)
	for (i = 1; i <= rows(text); i++) text[i] = assertlist_replace_safe(text[i])
	st_sstore(., name, text)
}

// Values of float variables, for comments. A float holds about 7 digits, and Excel shows what is stored: 175.88 is
// 175.8800048828125. Use the shortest number that is the same float, and say that it is rounded
void assertlist_replace_short(string scalar name, string scalar typevar)
{
	string colvector	text, type
	string scalar		brief
	real scalar			i, j, x

	text = st_sdata(., name)
	type = st_sdata(., typevar)
	for (i = 1; i <= rows(text); i++) {
		if (strtrim(type[i]) != "float") continue
		x = strtoreal(subinstr(text[i], ",", "."))
		if (x >= . | x == trunc(x)) continue
		for (j = 9; j <= 14; j++) {
			brief = strtrim(strofreal(x, "%" + strofreal(j) + ".0g"))
			if (floatround(strtoreal(subinstr(brief, ",", "."))) == floatround(x)) {
				if (strtoreal(subinstr(brief, ",", ".")) != x) text[i] = brief + " (rounded)"
				break
			}
		}
	}
	st_sstore(., name, text)
}

// The columns as text, in the variables NAMES. Numbers are written without rounding, and dates as Excel shows them
void assertlist_replace_text(string scalar file, string scalar sheet, string scalar names, string scalar textframe)
{
	class xl scalar		b
	string matrix		type, shown
	string colvector	formats
	string scalar		current
	real matrix			x
	real scalar			i, j, k, cols

	b = xl()
	b.load_book(file)
	b.set_sheet(sheet)
	cols = cols(tokens(names))
	type = b.get_cell_type((2, st_nobs()+1), (1, cols))
	x = b.get_number((2, st_nobs()+1), (1, cols))
	b.close_book()

	current = st_framecurrent()
	st_framecurrent(textframe)
	shown = st_sdata(., 1..cols)
	st_framecurrent(current)

	// The shortest format that gives back the same number
	formats = "%" :+ strofreal(9::21) :+ ".0g"
	for (k = 1; k <= cols; k++) {
		for (i = 1; i <= st_nobs(); i++) {
			// A number that is shown as a number. With set dp comma, 1.5 is shown as 1,5
			if (type[i,k] != "string" & x[i,k] < . & strtoreal(subinstr(shown[i,k], ",", ".")) < .) {
				for (j = 1; j <= rows(formats); j++) {
					shown[i,k] = strofreal(x[i,k], formats[j])
					if (strtoreal(subinstr(shown[i,k], ",", ".")) == x[i,k]) break
				}
			}
		}
	}
	st_sstore(., tokens(names), shown)
}
end

********************************************************************************
********************************************************************************
******				Read the type and value of cells in one column		   *****
********************************************************************************
********************************************************************************
version 16
mata:
void assertlist_replace_read(string scalar file, string scalar sheet, real scalar col,
	string scalar kind, string scalar ms, string scalar number, string scalar textframe)
{
	class xl scalar		b
	string colvector	type, shown
	string scalar		current
	real colvector		x
	real scalar			i, t

	b = xl()
	b.load_book(file)
	b.set_sheet(sheet)
	type = b.get_cell_type((2, st_nobs()+1), col)
	x = b.get_number((2, st_nobs()+1), col)
	b.close_book()

	// The sheet as text. This is needed because get_cell_type() says "numeric" for a date
	// if the date format is not one that is built into Excel, such as dd/mm/yyyy
	// With set dp comma, a number such as 1.5 is shown as 1,5
	current = st_framecurrent()
	st_framecurrent(textframe)
	shown = st_sdata(., col)
	st_framecurrent(current)

	for (i = 1; i <= st_nobs(); i++) {
		if (type[i] == "string") {
			st_store(i, ms, .)
			st_sstore(i, kind, "s")
		}
		else if (x[i] < . & shown[i] != "" & strtoreal(subinstr(shown[i], ",", ".")) >= .) {
			// Excel counts days from 31dec1899 and has a day 29feb1900 that did not exist
			t = round((x[i] - 21916 + (x[i] < 60)) * 86400000)
			st_store(i, ms, t)
			st_store(i, number, .)
			st_sstore(i, kind, (x[i] < 1 ? "h" : (mod(t, 86400000) == 0 ? "d" : "t")))
		}
		else if (x[i] < .) {
			st_store(i, ms, .)
			st_store(i, number, x[i])
			st_sstore(i, kind, "n")
		}
	}
}
end
