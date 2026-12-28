*! assertlist_cleanup version 1.26 - Biostat Global Consulting - 2026-12-28

* This program can be used after assertlist to cleanup the column
* names and make them more user friendly

*******************************************************************************
* Change log
* 				Updated
*				version
* Date 			number 	Name			What Changed
* 2018-02-08	1.00	MK Trimner		Original Version
* 2018-04-10	1.01	MK Trimner		Added sorting option and broke into programs
* 2018-05-10	1.02	MK Trimner		Corrected typo
* 2018-06-06	1.03	MK Trimner		Added code to strip .xls or .xlsx extension
* 2018-09-13	1.04	MK Trimner		Added code to destring id variables when possible
*										Had to add code to create a temp string variable as well
*										in rename program
* 2018-09-27	1.05	MK Trimner		Added code to strip .xls or .xlsx extension from NAME
* 2018-10-04	1.06	MK Trimner		Added a min of 30 for column width to prevent errors with 
*										column widths that are too long
* 										Also added txtwrap for entire sheet after all other formatting
*										is completed.
* 2018-10-10	1.07	MK Trimner		Corrected message
* 2018-10-24	1.08	Dale Rhoda		Use numtobase26() to pull the Excel column name we need
* 2018-11-21	1.09	MK Trimner		-Removed CONCATENATE formula (Replace command) and put
*										in replace program to speed up process.
*										- Added code to set column width to 0 if 
*										replace column or var type
* 2019-02-21	1.10	MK Trimner		Cleaned up formatting excel subprogram to remove code  
*										Also changed it to format each tab rather than each column at a time
*										Adjusted column width criteria so it takes into account the difference
*										between varname and value lengths rather than if name is greater
*										than values
* 2019-04-14	1.11	MK Trimner		Removed column for replace statement
*										and all code related
* 2020-04-09	1.12	MK Trimner		Added code to allow for LIST option with FIX spreadsheets
*										changed column width
*										Added new names for Assertlist Summary tab to show idlist checklist and list values
* 2020-08-13	1.13	MK Trimner		Added code to cleanup ID tab if populated
*										Changed syntax check for "fix" tabs
* 2020-09-07	1.14	MK Trimner		Added idsort to non-fix tabs as well
* 2020-09-09			MK Trimner		Removed Completed from sequence number	
* 2021-03-31	1.15	MK Trimner		Added noFormat option to allow Stata to run faster and avoid Excel formatting errors due to large size
* 2022-03-14	1.16	MK Trimner		Added txtwrap option to the rows in the failed assertion tabs 	
* 2023-01-31	1.17	MK Trimner		Changed the noFORMAT option to be FORMAT. the default will now be to not format. 
*										Added fmtids when using stata version >= 15
*				1.18	MK Trimner		Changed a formatting to be >= 3		
* 2026-02-11	1.19	MK Trimner		Trim down formatting to use the same formatids as previously used
*										Added keepcellfmt to export option
*										Added simplify option to hide things in the Assertlist_Summary tab
*										Added code to highlight the cells in fix tab that should be yellow _al_correct_var_#
*										Adjusted code to simplify formatting
* 2026-12-22	1.20	Claude for D Rhoda	Merged with MK Trimner's version 1.19, which was not in the BGC repository.
*										Corrected the 1.19 highlighting, which left out the last row
*										Hiding the variable type columns no longer formats blank rows below the data
*										Requires Stata 16 or later; removed the Stata 14 formatting code
*										IDSORT sorts by IDLIST, then row number and assertion
*										IDSORT keeps string IDs such as 0003 as strings
*										Long numeric values no longer cause an error
*										Can be run more than once on the same file
*										FORMAT works on sheets with one row and if assertlist was not run in this session
*										Variable names such as n and sheet, and long names, no longer cause errors
*										Data in memory is preserved
* 2026-12-22	1.21	Claude for D Rhoda	Dates already typed as corrections are kept when FORMAT or IDSORT is used. They are
*										written as text, such as 06/Jan/2025, which assertlist_replace can read
*										Removed the lines that began with capture program drop
*										Sheets that assertlist did not make are left alone
*										Column names are written without putexcel, so the user's own putexcel set is kept
*										Renamed the Mata object b to al_b, so a user's Mata object is not overwritten
*										Corrected typos
*										Changed the column name Assertion Syntax That Failed to Assertion Syntax, because the
*										summary sheet also lists assertions that passed. Files with the old name still work
* 2026-12-22	1.22	Claude for D Rhoda	Dates typed as corrections are kept whatever their Excel date format. Version 1.21
*										kept only those with a built-in format
*										Column names are written all at once. Version 1.21 was slow with many columns
*										FORMAT gives Excel's text format to the yellow cells of string variables, so 0005 stays 0005
*										Columns that the user added keep their names, and keep their format on FIX sheets
* 2026-12-22	1.23	Claude for D Rhoda	IDSORT keeps every digit of numeric IDs. Before, an ID such as 1.1 stored as float
*										changed slightly, so assertlist_replace could not find the row
*										Corrected a comment
* 2026-12-25	1.24	Claude for D Rhoda	FIX sheets made by assertlist 2.29 have a column for the result of a review
*										Give it a title that shows the two entries, and make its cells light blue with FORMAT
* 2026-12-26	1.25	Claude for D Rhoda	If Excel stored a number or a date for a string variable, FORMAT and IDSORT leave it as it is, so
*										assertlist_replace still notices it. Before, it became text and was used without a warning.
*										The same for a number in a string ID, in a row added by hand
*										A sheet that has no rows, because someone deleted or emptied them, is not changed. Before, it
*										stopped the program
* 2026-12-28	1.26	Claude for D Rhoda	Add a column named Note on the right of each FIX sheet, for comments by the reviewer, unless the
*										sheet has a column named Note or Notes. assertlist_replace puts the notes in the .do file
*										New name for the column that assertlist 2.31 adds to the summary sheet with REVIEWED
*******************************************************************************
*
* Contact Dale Rhoda (Dale.Rhoda@biostatglobal.com) with comments & suggestions.
*

program define assertlist_cleanup

	version 16
	syntax  , EXCEL(string asis) [ NAME(string asis) IDSORT FORMAT SIMPLIFY]

	* Put the user's data back in memory when the program ends
	preserve
	
	noi di as text "Confirming excel file exists..."
	
	* If the user specified a .xls or .xlsx extension in NAME or EXCEL, strip it off here
	foreach v in excel name {
		if lower(substr("``v''",-4,.)) == ".xls"  ///
			local `v' `=substr("``v''",1,length("``v''")-4)'
		if lower(substr("``v''",-5,.)) == ".xlsx" ///
			local `v' `=substr("``v''",1,length("``v''")-5)'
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
		
		* Describe excel file to determine how many sheets are present
		capture import excel using "`excel'.xlsx", describe
		local f `=r(N_worksheet)'
			
		* If user requests a new file name, create copy and save as NAME
		if "`name'"!="" {
			noi di as text "Making copy of excel file named: `name'.xlsx..."
			copy "`excel'.xlsx" "`name'.xlsx", replace
			
			* Set excel local to new file name
			local excel `name'
		}


		* Go through each of the sheets
		forvalues b = 1/`f' {
			
			* Create a local that will hold the length of each header
			local passthrough 0
			local hide 0
			local highlight
			local review
			local note
			
			* Bring in the sheet
			capture import excel using "`excel'.xlsx", describe
			
			* Capture the sheet name			
			local sheet `=r(worksheet_`b')'
			
			if "`sheet'" == "List of IDs failed assertions" assertlist_cleanup_id_tab, excel(`excel') sheet(`sheet') `format'
			else {
		
				* Import file
				noi di as text "Importing excel sheet: `sheet'..."
				capture import excel "`excel'.xlsx", sheet("`sheet'") firstrow clear allstring
				
				* Leave the sheet alone if it is empty or was not made by assertlist
				local ours 0
				if _rc == 0 & c(k) > 0 {
					assertlist_cleanup_names, sheet(`sheet')
					capture confirm variable _al_check_sequence, exact
					if _rc == 0 local ours 1
				}
				if `ours' == 0 {
					noi di as text "Sheet `sheet' was not made by assertlist, so it is not changed."
					continue
				}
				
				* If every row was deleted or emptied, there is nothing to do
				local filled 0
				foreach v of varlist * {
					qui count if !missing(`v')
					if r(N) > 0 local filled 1
				}
				if `filled' == 0 {
					noi di as text "Sheet `sheet' has no rows, so it is not changed."
					continue
				}
				
				* FORMAT and IDSORT would remove the date format from corrections that were already typed
				if lower(substr("`sheet'",-4,.)) == "_fix" & "`format'`idsort'" != "" {
					mata: assertlist_cleanup_dates("`excel'.xlsx", "`sheet'", `=_N+1', `c(k)')
					import excel "`excel'.xlsx", sheet("`sheet'") firstrow clear allstring
					assertlist_cleanup_names, sheet(`sheet')
				}
				
				* Grab column count
				qui describe
				local columns = r(k)
				local rows = `=`r(N)'+1'
				
				* Create a local with the cell range for sheet
				local range `=r(range_`b')'
					
				* Set local for max number of vars checked
				local max 0
				local start 2
				* If it is a fix sheet, sort the variables by id
				if lower(substr("`sheet'",-4,.)) == "_fix" {
				
					* Grab the max number of vars checked
					qui {
						capture confirm var _al_num_var_checked
						if _rc==0 {
							tempvar num_var_checked_l
							destring _al_num_var_checked, gen(`num_var_checked_l')
							qui summarize `num_var_checked_l'
							local max `=r(max)'
							local start 3
							drop `num_var_checked_l'
						}
					}
				}
				
				if "`sheet'" != "Assertlist_Summary" & "`idsort'"!="" assertlist_cleanup_idsort, excel(`excel') sheet(`sheet') max(`max') start(`start') `format'
		
				* Remove _al from var names
				local n 1
				local lastcolumn 0
				local hasnote 0
				local note

				noi di as text "Renaming variables and formatting columns..."
				foreach v of varlist * {
					
					if "`v'" == "_al_correct_var_1" local highlight highlight(`n')
					if "`v'" == "_al_review_OK_or_UNABLE" local review review(`n')
					if substr("`v'",1,4) == "_al_" local lastcolumn `n'
				
					* A column for notes that is there already, to the right of the columns that assertlist made
					if substr("`v'",1,4) != "_al_" & "`highlight'" != "" {
						if inlist(lower(strtrim(`"`: variable label `v''"')),"note","notes") local hasnote 1
						if strtrim(`"`: variable label `v''"') == "Note" local note note(`n')
					}
					
					* Rename all the variables
					assertlist_cleanup_rename, excel(`excel') sheet(`sheet') n(`n') ///
						max(`max') var(`v') passthrough(`passthrough') hide(`hide') rows(`rows') `format'
								
					* IDSORT writes the sheet again, so then every name has to be written
					if "`idsort'" != "" local skip`n' 0
					
					local ++n
				}
			
				* Add a column for notes on the right of a FIX sheet
				if lower(substr("`sheet'",-4,.)) == "_fix" & "`highlight'" != "" & `hasnote' == 0 {
					local head`n' Note
					local skip`n' 0
					local note note(`n')
					local ++n
				}
				mata: assertlist_cleanup_header("`excel'.xlsx", "`sheet'", `=`n'-1')
			}
			
			* Format header row for each tab
			if "`format'" != "" assertlist_cleanup_format_header, excel(`excel') sheet(`sheet') ///
				passthrough(`passthrough') hide(`hide') `simplify' `highlight' `review' `note' lastcolumn(`lastcolumn')
		}
	}

end


********************************************************************************
********************************************************************************
******			Original variable names for a sheet cleaned earlier		   *****
********************************************************************************
********************************************************************************
* If assertlist_cleanup has already run on the file, the variable labels hold the
* user friendly headers. Go back to the original names so the program can run again.
* Nothing changes on a sheet that has not been cleaned.
program define assertlist_cleanup_names

	syntax, SHEET(string asis)

	qui {
		foreach v of varlist * {
			local label : variable label `v'
			local label = subinstr("`label'",char(9)," ",.)
			local name
			if "`label'"=="Assertion Sequence Number" 								local name check_sequence
			if "`label'"=="Observation Number in Dataset" 							local name obs_number
			if "`label'"=="Assertion Syntax"										local name assertion_syntax
			* Files cleaned before version 1.21 have this name
			if "`label'"=="Assertion Syntax That Failed"							local name assertion_syntax
			if "`label'"=="User Specified Additional Information"					local name tag
			if "`label'"=="Total Number of Observations Included in Assertion"		local name total
			if "`label'"=="Number That Passed Assertion"							local name number_passed
			if "`label'"=="Number That Failed Assertion"							local name number_failed
			if "`label'"=="Of Those That Failed, Number Not Listed Because Reviewed Earlier"	local name number_reviewed
			if "`label'"=="Note" & "`sheet'"=="Assertlist_Summary"					local name note1
			if "`label'"=="Sheet Name That Contains Assertion Output"				local name sheet
			if "`label'"=="Variables Provided in IDLIST Option"						local name idlist
			if "`label'"=="Variables Provided in LIST Option"						local name list
			if "`label'"=="Variables Provided in CHECKLIST Option"					local name checklist
			if "`label'"=="Number of Variables Checked in Assertion"				local name num_var_checked
			if strpos("`label'","Name of Variable ")==1								local name var_`=word("`label'",4)'
			if strpos("`label'","Value type of Variable ")==1						local name var_type_`=word("`label'",5)'
			if strpos("`label'","Current Value of Variable ")==1					local name original_var_`=word("`label'",5)'
			if strpos("`label'","If Not Corrected: ")==1							local name review_OK_or_UNABLE
			if strpos("`label'","Blank Space for User ")==1							local name correct_var_`=word("`label'",-1)'
			if "`label'"=="List of Variables Used to Identify Line in Assertion"	local name idlist
			if "`label'"=="Number of Assertions Line Failed"						local name number_assertions_failed
			if strpos("`label'","Assertion Tag or Syntax for ")==1					local name assertion_details`=regexr(word("`label'",6),"[a-z]+$","")'
			if "`name'" != "" rename `v' _al_`name'
		}
	}
end

********************************************************************************
********************************************************************************
******							Assertlist Cleanup Sort					   *****
********************************************************************************
********************************************************************************
program define assertlist_cleanup_idsort

	syntax, EXCEL(string asis) SHEET(string asis) MAX(int) START(int) [FORMAT]

	noi di as text "Sort sheet by ID Variables..."

	qui {
		* Double check that IDlist provided is the same as previously used
		* First list the columns that hold text in the sheet; these must not be destringed,
		* or string IDs such as 0003 would become 3
		tempname typed
		frame create `typed'
		frame `typed' {
			import excel using "`excel'.xlsx", sheet("`sheet'") firstrow clear
			assertlist_cleanup_names, sheet(`sheet')
			ds, has(type string)
			local textcols `r(varlist)'
		}
		local e
		foreach v of varlist * {
			if strpos("`e'","_al_assertion_syntax")==0  {
				local e `e' `v' 
				if !`: list v in textcols' {
					capture destring `v', replace
					* The sheet in memory was imported as text, which can have fewer digits than the cells
					* Use the numbers in the cells, or a float ID such as 1.1 would no longer match
					capture confirm numeric variable `v'
					if _rc == 0 {
						recast double `v'
						mata: assertlist_cleanup_numbers("`typed'", "`v'")
					}
				}
			}
		}
		frame drop `typed'
				
		* The sheet will be written as text. Set aside the numbers and dates that Excel stored for a
		* string variable or a string ID, to put them back after the rows are sorted
		local keepcols
		local keeptypes
		local keepvars
		if lower(substr("`sheet'",-4,.)) == "_fix" {
			local beforeassertion 1
			local col 0
			foreach v of varlist * {
				local ++col
				if "`v'" == "_al_assertion_syntax" local beforeassertion 0
				local typevar
				if substr("`v'",1,16) == "_al_correct_var_" local typevar = subinstr("`v'","_al_correct_var_","_al_var_type_",1)
				else if `beforeassertion' == 1 & substr("`v'",1,4) != "_al_" & `: list v in textcols' local typevar ID
				if "`typevar'" == "" continue
				tempvar number`col' kind`col'
				gen double `number`col'' = .
				gen str1 `kind`col'' = ""
				local keepcols `keepcols' `col'
				local keeptypes `keeptypes' `typevar'
				local keepvars `keepvars' `number`col'' `kind`col''
			}
			if "`keepcols'" != "" mata: assertlist_cleanup_keep("`excel'.xlsx", "`sheet'", "`keepcols'", "`keeptypes'", "`keepvars'")
		}
		
		* Determine the number of words in previous IDlist
		* Need to subtract 1 as _al_assertion_syntax is included in list
		local enum = `= wordcount("`e'") - 1'
			
		* Create local with the idlist
		* Start at the 3rd word in `e' as the first two are 
		* check_sequence and num_var_checked
		local elist
		forvalues i = `start'/`enum' {
			local elist `elist' `=word("`e'",`i')'
		}
							
		* sort by the user's ids found in elist, then by row number and assertion
		* Rows with no assertion number go last
		local obsvar _al_obs_number
		local elist : list elist - obsvar
		tempvar added
		gen byte `added' = missing(_al_check_sequence)
		sort `added' `elist' _al_obs_number _al_check_sequence
		drop `added'
		if "`keepcols'" != "" {
			tempname kept
			frame put `keepvars', into(`kept')
			drop `keepvars'
		}
		
		* Export the new sorted data
		export excel using "`excel'.xlsx", sheet("`sheet'") sheetmodify ///
					firstrow(var) nolabel datestring("%tdDD/Mon/CCYY") keepcellfmt
		
		if "`keepcols'" != "" {
			frame `kept': mata: assertlist_cleanup_putback("`excel'.xlsx", "`sheet'", "`keepcols'", "`keepvars'")
			frame drop `kept'
		}
				
	}
end

********************************************************************************
********************************************************************************
******						Rename Excel Variables 						   *****
********************************************************************************
********************************************************************************
program define assertlist_cleanup_rename

syntax  , EXCEL(string asis) SHEET(string asis) N(int) MAX(int) VAR(varlist) ///
			PASSTHROUGH(string asis) HIDE(string asis) ROWS(int) [FORMAT]
	qui {

		local v `var'
		
		* Reset two locals that will be trigger column width formatting
		local hide_var
		
		* Grab the max length for formatting
		tempvar len
		if substr("`: type `v''",1,3) != "str" tostring(`v'), replace format(%21.0g)
		gen `len'=length(`v')
		
		qui summarize `len'
		local m`n'1=`=r(max) + 1'

		drop `len'
					
		* A column that assertlist did not name keeps the name it has in the sheet
		local skip 0
		local header `=subinstr("`v'","_al_","",1)'
		if substr("`v'",1,4) != "_al_" {
			local skip 1
			local header : variable label `v'
		}
			
		if "`v'"=="_al_check_sequence" 	local header Assertion Sequence Number 
		if "`v'"=="_al_obs_number" 		local header Observation Number in Dataset 
		if "`v'"=="_al_assertion_syntax"	local header Assertion Syntax
		if "`v'"=="_al_tag" 				local header User Specified Additional Information
		if "`v'"=="_al_total"				{
			local header Total Number of Observations Included in Assertion
			local m`n'1 17
		}	
		if "`v'"=="_al_number_passed"		local header Number That Passed Assertion
		if "`v'"=="_al_number_failed"		local header Number That Failed Assertion
		if "`v'"=="_al_number_reviewed" 	local header Of Those That Failed, Number Not Listed Because Reviewed Earlier
		if "`v'"=="_al_note1"				local header Note
		if "`v'"=="_al_sheet"			local header Sheet Name That Contains Assertion Output
		if "`v'"=="_al_idlist"		local header Variables Provided in IDLIST Option
		if "`v'"=="_al_list"			local header Variables Provided in LIST Option
		if "`v'"=="_al_checklist"		local header Variables Provided in CHECKLIST Option

		if "`v'"=="_al_num_var_checked"	local header Number of Variables Checked in Assertion
		* Stata keeps 80 characters of a column name that is not a valid variable name, so this has fewer
		if "`v'"=="_al_review_OK_or_UNABLE" {
			local header If Not Corrected: OK = Matches Source Record, UNABLE = Could Not Check Record
			local m`n'1 20
		}
				
		if `max'!=0 {
			forvalues i = 1/`max' {
				if "`v'"=="_al_var_`i'"			local header Name of Variable `i' Checked in Assertion
				if "`v'"=="_al_var_type_`i'"		{
					local header Value type of Variable `i'
					local hide_var yes
				}
				if "`v'"=="_al_original_var_`i'"	local header Current Value of Variable `i'
				if "`v'"=="_al_correct_var_`i'"	{
					local header Blank Space for User to Provide Correct Value of Variable `i' 
					local m`n'1 20
				}
			}
		}
		
		* also create local with max of variable name
		local m`n'2 =length(`"`macval(header)'"')
							
		* Put the new variable name into excel file
		c_local head`n' `"`macval(header)'"'
		c_local skip`n' `skip'

		if "`hide_var'"=="yes" local hide `hide' `n' 
		
		*if `n'==1 local passthrough `m`n'2'
		local passthrough `passthrough' `m`n'2'
	
		* Pass through the locals
		foreach v in passthrough hide { 
			c_local `v' ``v''
		}
	}
end

********************************************************************************
********************************************************************************
******							Format Excel Tabs						   *****
********************************************************************************
********************************************************************************

program define assertlist_cleanup_format_header

	syntax , EXCEL(string asis) SHEET(string asis) PASSTHROUGH(string asis) HIDE(string asis) [SIMPLIFY HIGHLIGHT(integer 0) REVIEW(integer 0) NOTE(integer 0) LASTCOLUMN(integer 0)]
	
	* Format the width of each column
	* use mata to populate table formatting
	qui {
		mata: al_b = xl()
		mata: al_b.load_book("`excel'.xlsx")
		mata: al_b.set_mode("open")
		
		mata: al_b.set_sheet("`sheet'")
		
		* Determine the column widths
		noi import excel using "`excel'.xlsx", sheet("`sheet'") ///
		firstrow allstring clear
		describe
						
		local m_v=`=r(k)'
		local r_v=`=r(N)'
		
		* On a FIX sheet, do not format columns that the user added on the right
		if `highlight' != 0 & `lastcolumn' > 0 local m_v `lastcolumn'
		
		local i 1
		foreach v of varlist * {
			tempvar len
			gen `len'=length(`v')
			summarize `len'
			local m`i'1=min(`=`r(max)'+2',25)
			local m`i'2=word("`passthrough'",`i')
			drop `len'
			
			local ++i
		}
		
		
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
			local width = max(`=`m`i'1'+4',10)
			if `m`i'2' - `m`i'1' > 5 local width `=`m`i'1'+ 13'
			if `m`i'2' - `m`i'1' > 15 local width `=`m`i'1'+ 15'
			local cw `=min(30,`width')'
			
			mata format_width_`cw' = al_b.add_fmtid()
			mata: al_b.fmtid_set_text_wrap(format_width_`cw', "on")
			mata: al_b.fmtid_set_column_width(format_width_`cw',`i',`i', `cw')
			mata: al_b.fmtid_set_horizontal_align(format_width_`cw', "left")
			mata: al_b.set_fmtid((2,`=`r_v'+1'),`i',format_width_`cw')

		}
		
		* Highlight the correct values yellow
		if "`highlight'"!="0" {
		
			* Create fmtid for highlighting
			mata format_highlight = al_b.add_fmtid()
			mata: al_b.fmtid_set_fill_pattern(format_highlight, "solid","yellow")

			* The same for string variables, but with Excel's text format
			mata format_highlight_text = al_b.add_fmtid()
			mata: al_b.fmtid_set_fill_pattern(format_highlight_text, "solid","yellow")
			mata: al_b.fmtid_set_number_format(format_highlight_text, "text")

			forvalues v = `highlight'(4)`m_v' {
				mata: al_b.set_fmtid((2,`=`r_v'+1'),`v', format_highlight)
				mata: assertlist_cleanup_textcells(al_b, 2, `v', format_highlight_text)
				mata: assertlist_cleanup_datecells(al_b, `v')
			}
		}
	
		* The cells for the result of a review are light blue
		if `review' > 0 {
			mata format_review = al_b.add_fmtid()
			mata: al_b.fmtid_set_fill_pattern(format_review, "solid","lightblue")
			mata: al_b.fmtid_set_text_wrap(format_review, "on")
			mata: al_b.fmtid_set_horizontal_align(format_review, "left")
			mata: al_b.set_fmtid((2,`=`r_v'+1'),`review',format_review)
		}
		
		* The column for notes that this program adds has the same kind of title, and is wide
		if `note' > 0 {
			mata: al_b.set_fmtid(1,`note',assertlist_header)
			mata format_note = al_b.add_fmtid()
			mata: al_b.fmtid_set_text_wrap(format_note, "on")
			mata: al_b.fmtid_set_column_width(format_note,`note',`note',40)
			mata: al_b.fmtid_set_horizontal_align(format_note, "left")
			mata: al_b.set_fmtid((2,`=`r_v'+1'),`note',format_note)
		}
		
		foreach l in `=substr("`hide'",3,.)' {	
			mata format_hide_`l' = al_b.add_fmtid()
			mata: al_b.fmtid_set_column_width(format_hide_`l',`l',`l',0)

			mata: al_b.set_fmtid(1,`l',format_hide_`l')
		}

		* Hide columns the user does not need when SIMPLIFY is specified
		if "`simplify'" != "" & "`sheet'" == "Assertlist_Summary" {
			foreach v in 7 9 10 11 {
				mata format_hide_`v' = al_b.add_fmtid()
				mata: al_b.fmtid_set_column_width(format_hide_`v',`v',`v',0)
		
				mata: al_b.set_fmtid((1,`=`r_v'+1'),`v',format_hide_`v')
			}
		}

		* Set the row height 
		mata: al_b.set_row_height(1,1,80)
		
		mata al_b.close_book()		
	}
	
end

********************************************************************************
********************************************************************************
******						Rename Excel Variables 						   *****
********************************************************************************
********************************************************************************
program define assertlist_cleanup_id_tab

syntax  , EXCEL(string asis) SHEET(string asis) [FORMAT]

	qui {
	    
		* Import file
		noi di as text "Importing excel sheet: `sheet'..."
		import excel "`excel'.xlsx", sheet("`sheet'") firstrow clear allstring
	    		
		assertlist_cleanup_names, sheet(`sheet')
		
		* Put the new variable name into excel file
		local n 1
		foreach v of varlist * {
			local header `v'
			if "`v'" == "_al_idlist" 					local header List of Variables Used to Identify Line in Assertion
			if "`v'" == "_al_number_assertions_failed" 	local header Number of Assertions Line Failed
			if "`v'" == "_al_obs_number" 				local header Observation Number in Dataset
			if regexm("`v'","^_al_assertion_details([0-9]+)$") {
				local i `=regexs(1)'
				local abbreviation st
				if `=substr("`i'",-1,1)' == 2 local abbreviation nd
				if `=substr("`i'",-1,1)' == 3 local abbreviation rd
				if inlist("`=substr("`i'",-1,1)'","4","5","6","7","8","9","0") local abbreviation th
				if `i' >= 11 & `i' <= 19 local abbreviation th
				local header Assertion Tag or Syntax for `i'`abbreviation' Failed Assertion
			}
			
			local head`n' `header'
			local ++n
		}
		mata: assertlist_cleanup_header("`excel'.xlsx", "`sheet'", `=`n'-1')
	}
end

********************************************************************************
********************************************************************************
******		Write dates typed as corrections as text, such as 06/Jan/2025  *****
********************************************************************************
********************************************************************************
version 16
mata:
void assertlist_cleanup_dates(string scalar file, string scalar sheet, real scalar rows, real scalar cols)
{
	class xl scalar		b
	string colvector	type, shown, vartype
	string scalar		header
	real colvector		number
	real scalar			i, j, x

	b = xl()
	b.load_book(file)
	b.set_sheet(sheet)
	b.set_mode("open")
	for (j = 1; j <= cols; j++) {
		header = b.get_string(1, j)
		if (strpos(header, "Blank Space for User") == 0 & strpos(header, "_al_correct_var_") == 0) continue
		type = b.get_cell_type((2, rows), j)
		number = b.get_number((2, rows), j)
		// The data in memory are the sheet, imported as text. There a date is shown as a date and a
		// number as a number. get_cell_type() knows only the date formats that are built into Excel
		// With set dp comma, a number such as 1.5 is shown as 1,5
		shown = st_sdata(., j)
		// The type of the variable is two columns to the left. Leave a date that was typed for a string
		// variable, so assertlist_replace notices it. The type is empty in a row added by hand
		vartype = substr(st_sdata(., j-2), 1, 3)
		for (i = 1; i < rows; i++) {
			if (vartype[i] == "str" | vartype[i] == "") continue
			if (type[i] == "string" | number[i] >= . | shown[i] == "" | strtoreal(subinstr(shown[i], ",", ".")) < .) continue
			// Excel counts days from 31dec1899 and has a day 29feb1900 that did not exist
			x = round((number[i] - 21916 + (number[i] < 60)) * 86400000)
			if (number[i] < 1) b.put_string(i+1, j, strofreal(x, "%tcHH:MM:SS"))
			else b.put_string(i+1, j, strofreal(x, (mod(x, 86400000) == 0 ? "%tcDD/Mon/CCYY" : "%tcDD/Mon/CCYY_HH:MM:SS")))
		}
	}
	b.close_book()
}
end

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
void assertlist_cleanup_header(string scalar file, string scalar sheet, real scalar cols)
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
void assertlist_cleanup_textcells(class xl scalar b, real scalar first, real scalar col, real scalar fmtid)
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
******			Copy a numeric variable from another frame				   *****
********************************************************************************
********************************************************************************
version 16
mata:
void assertlist_cleanup_numbers(string scalar fromframe, string scalar name)
{
	string scalar	current
	real colvector	x

	current = st_framecurrent()
	st_framecurrent(fromframe)
	x = st_data(., name)
	st_framecurrent(current)
	st_store(., name, x)
}
end

********************************************************************************
********************************************************************************
******		Keep numbers and dates that were typed where text belongs	   *****
********************************************************************************
********************************************************************************
* assertlist_replace warns about a number, and refuses a date, that Excel stored for a string
* variable. That is possible only if the cell still holds the number or the date.
* Kinds: n number, d date, t date and time, h time without a date
version 16
mata:
string scalar assertlist_cleanup_kind(string scalar type, real scalar x, string scalar shown)
{
	if (type == "string" | x >= . | shown == "") return("")
	// With set dp comma, a number such as 1.5 is shown as 1,5
	if (strtoreal(subinstr(shown, ",", ".")) < .) return("n")
	if (x < 1) return("h")
	return(x == floor(x) ? "d" : "t")
}

string scalar assertlist_cleanup_dateformat(string scalar kind)
{
	if (kind == "d") return("dd/mmm/yyyy")
	return(kind == "t" ? "dd/mmm/yyyy hh:mm:ss" : "hh:mm:ss")
}

// COLS are columns of the sheet. TYPES has the variable with the type of the corrected value, or ID.
// VARS has two variables for each column, for the number and its kind. The data in memory are the sheet as text
void assertlist_cleanup_keep(string scalar file, string scalar sheet, string scalar cols, string scalar types, string scalar vars)
{
	class xl scalar		b
	real rowvector		col
	string rowvector	typevar, var
	string colvector	type, shown, vartype
	string scalar		kind
	real colvector		x
	real scalar			i, k

	col = strtoreal(tokens(cols))
	typevar = tokens(types)
	var = tokens(vars)
	b = xl()
	b.load_book(file)
	b.set_sheet(sheet)
	for (k = 1; k <= cols(col); k++) {
		type = b.get_cell_type((2, st_nobs()+1), col[k])
		x = b.get_number((2, st_nobs()+1), col[k])
		shown = st_sdata(., col[k])
		vartype = typevar[k] == "ID" ? J(st_nobs(), 1, "str") : substr(st_sdata(., typevar[k]), 1, 3)
		for (i = 1; i <= st_nobs(); i++) {
			if (vartype[i] != "str" & vartype[i] != "") continue
			kind = assertlist_cleanup_kind(type[i], x[i], shown[i])
			if (kind == "" | (typevar[k] == "ID" & kind != "n")) continue
			st_store(i, var[2*k-1], x[i])
			st_sstore(i, var[2*k], kind)
		}
	}
	b.close_book()
}

// The data in memory have only VARS, in the new order of the rows
void assertlist_cleanup_putback(string scalar file, string scalar sheet, string scalar cols, string scalar vars)
{
	class xl scalar		b
	real rowvector		col
	string rowvector	var
	string scalar		kind
	real scalar			i, k

	col = strtoreal(tokens(cols))
	var = tokens(vars)
	b = xl()
	b.load_book(file)
	b.set_mode("open")
	b.set_sheet(sheet)
	// Without this, the cell loses its color
	b.set_keep_cell_format("on")
	for (k = 1; k <= cols(col); k++) {
		for (i = 1; i <= st_nobs(); i++) {
			kind = st_sdata(i, var[2*k])
			if (kind == "") continue
			b.put_number(i+1, col[k], st_data(i, var[2*k-1]))
			// The cell may have the format of the row that was there before
			b.set_number_format(i+1, col[k], kind == "n" ? "text" : assertlist_cleanup_dateformat(kind))
		}
	}
	b.close_book()
}

// FORMAT gives every cell for a correction a new format. Without a date format, a date is only a number
void assertlist_cleanup_datecells(class xl scalar b, real scalar col)
{
	string colvector	type, shown, vartype
	string scalar		kind
	real colvector		x
	real scalar			i

	type = b.get_cell_type((2, st_nobs()+1), col)
	x = b.get_number((2, st_nobs()+1), col)
	shown = st_sdata(., col)
	vartype = substr(st_sdata(., col-2), 1, 3)
	for (i = 1; i <= st_nobs(); i++) {
		if (vartype[i] != "str" & vartype[i] != "") continue
		kind = assertlist_cleanup_kind(type[i], x[i], shown[i])
		if (kind != "" & kind != "n") b.set_number_format(i+1, col, assertlist_cleanup_dateformat(kind))
	}
}
end
