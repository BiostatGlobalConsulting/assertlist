*! assertlist_export_ids version 1.08 - Biostat Global Consulting - 2026-12-22

* This program can be used after assertlist or assertlist_cleanup to grab the list of IDs
* that failed all assertions in a spreadsheet and export to single tab.

*******************************************************************************
* Change log
* 				Updated
*				version
* Date 			number 	Name			What Changed
* 2020-08-13	1.00	MK Trimner		Original program
* 2020-09-01	1.01	MK Trimner		Corrected placement of sheetcount & datacount locals
* 2020-09-07	1.02	MK Trimner		Updated to accomodate idlist added to non-fix excel tabs
* 2021-03-31	1.03	MK Trimner		Added format option to allow for a faster Stata run 
*										and to avoid excel formatting errors for large spreadsheets
* 2022-03-29	1.04	MK Trimner		Added _al_obs_number to all assertions so changed this code to sort by _al_obs_number instead of idlist
*										idlist is used as a secondary sorting method
*										The tab now has one row per _al_obs_number instead of one row per set of IDs
* 2023-01-29	1.05	MK TRimner		Changed noFORMAT to FORMAT. it is more logical. The default now is to not format. 
*										Added fmtids if using stata version >=15
* 2024-03-20	1.06	MK trimner		Added code to only keep the _al_* variables
* 2026-01-21	1.07	MK Trimner		Added code to drop if missing _al_obs_number
*										Corrected code to provide the correct idlist
*										Cleaned up formatting to reduce the number of formatting ids
*										Added exclusion to not include "List of IDs failed assertions" if already created
* 2026-12-22			Claude			Change log only, no change to the code. The entries listed here were
*										written by Claude from the Git history. The edits they describe were made
*										by MK Trimner on the dates shown:
*										1.03: corrected the date, which was 2021-0-31
*										1.04 (2022-03-29): the line about one row per _al_obs_number
* 2026-12-22	1.08	Claude for D Rhoda	Merged with MK Trimner's version 1.07, which was not in the BGC repository
*										Requires Stata 16 or later; removed the Stata 14 formatting code
*										ID values that repeat a word, such as New New York, are no longer shortened
*										String IDs such as 0003 stay strings
*										A cell is left blank if that ID was not used in any assertion the row failed
*										Message instead of error if no assertions failed
*										FORMAT works if only one row failed
*										Variable names such as n no longer cause errors
*										Data in memory is preserved
*******************************************************************************
*
* Contact Dale Rhoda (Dale.Rhoda@biostatglobal.com) with comments & suggestions.
*
capture program drop assertlist_export_ids
program define assertlist_export_ids

	version 16
	syntax  , EXCEL(string asis) [FORMAT]

	* Put the user's data back in memory when the program ends
	preserve

	qui {
		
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
			noi di as error "Spreadsheet provided in macro EXCEL does not exist." ///
					" Current value provided was: `excel'"
					
			noi di as error "Exiting program..."
			exit 99
					
		}
		else {

			* Now lets create a single dataset with the cards that need reviewed
			capture import excel using "`excel'.xlsx", describe
			local f `=r(N_worksheet)'
			
			local sheetcount 0
			local datacount 0
			local idvars
			local textids

			forvalues b = 1/`f' {
								
				* Bring in the sheet
				capture import excel using "`excel'.xlsx", describe
						
				* Capture the sheet name			
				local sheet `=r(worksheet_`b')'
				
				* Skip the summary and the tab made by an earlier run of this program
				if !inlist("`sheet'", "Assertlist_Summary", "List of IDs failed assertions") {
					
					local ++sheetcount
					
					* Import file
					noi di as text "Importing excel sheet: `sheet'..."
					
					* Note which columns hold text, so IDs such as 0003 stay text
					import excel "`excel'.xlsx", sheet("`sheet'") firstrow clear
					ds, has(type string)
					local textcols `r(varlist)'
					import excel "`excel'.xlsx", sheet("`sheet'") firstrow clear allstring
					
					* Only keep the variables needed 
					local clean 0
					capture confirm var _al_check_sequence
					if _rc != 0 {
					    local clean 1
						capture rename AssertionSequenceNumber		 	_al_check_sequence
						capture rename UserSpecifiedAdditionalInform 	_al_tag
						capture rename ObservationNumberinDataset		_al_obs_number
						capture rename AssertionSyntaxThatFailed		_al_assertion_syntax
						
						capture drop NumberofVariablesCheckedinA
						
					}
					capture drop _al_num_var_checked
						
					* Create local with keep variables 
					local keepvars 
					local vcount 0
					foreach v of varlist* {
						if `vcount' == 0 local keepvars `keepvars' `v'
						if "`v'" == "_al_tag" local ++vcount 
					}
					keep `keepvars'
					
					* Drop blank rows
					drop if missing(_al_obs_number)
						
					tempfile data
					save `data', replace
					
					capture confirm file "`data'" 
					if _rc == 0 {
						use "`data'", clear
									
						* Create an idlist from the variables
						local idlist
						foreach v of varlist* {
							if !inlist("`v'","_al_tag", "_al_check_sequence", "_al_assertion_syntax","_al_obs_number") local idlist `idlist' `v'
						}
				
						local idvars : list idvars | idlist
						local textcols : list textcols & idlist
						local textids : list textids | textcols
				
						gen _al_idlist = "`idlist'"	
						replace _al_idlist = "_al_obs_number" if missing(_al_idlist)
						duplicates drop
				
						local ++datacount 
						if `sheetcount' == 1  & `datacount' == 1 {
							tempfile assertion_ids_for_review
							save `assertion_ids_for_review', replace
						}
						else {
							append using `assertion_ids_for_review'
							duplicates drop
							save `assertion_ids_for_review', replace
						}
					}
					
				}
			}
		
			if `sheetcount' == 0 {
				noi di as text "No failed assertions in `excel'.xlsx, so no ID tab was made."
				exit
			}
			
			noi di as text "Create one dataset..."
			* replace tag value
			replace _al_tag = _al_check_sequence + " : " + _al_tag if !missing(_al_tag)
			replace _al_tag = _al_check_sequence + " : " + _al_assertion_syntax if missing(_al_tag)
			
			drop _al_assertion_syntax
			
			rename _al_tag _al_assertion_details
			
			destring _al_check_sequence, replace
			capture destring _al_obs_number, replace
			
			* Sheets can have different IDLISTs. If a row has no value for an ID on one
			* sheet and exactly one value on the others, fill it in.
			foreach v in `idvars' {
				tempvar other anyother
				bysort _al_obs_number (`v'): gen byte `other' = !missing(`v') & `v' != `v'[_N]
				bysort _al_obs_number: egen byte `anyother' = max(`other')
				bysort _al_obs_number (`v'): replace `v' = `v'[_N] if missing(`v') & `anyother' == 0
				drop `other' `anyother'
				if !`: list v in textids' destring `v', replace
			}
			
			* One row for each row number and set of ID values
			egen long _al_row = group(_al_obs_number `idvars'), missing
			
			* List the ID variables used for this row on any sheet
			tempvar used anyused newlist
			gen `newlist' = ""
			foreach v in `idvars' {
				gen byte `used' = strpos(" " + _al_idlist + " ", " `v' ") > 0
				bysort _al_row: egen byte `anyused' = max(`used')
				replace `newlist' = `newlist' + " `v'" if `anyused' == 1
				drop `used' `anyused'
			}
			replace _al_idlist = cond(`newlist' == "", "_al_obs_number", strtrim(`newlist'))
			drop `newlist'
			
			bysort _al_row (_al_check_sequence _al_assertion_details): gen _al_n = _n
				
			drop _al_check_sequence
			reshape wide _al_assertion_details, i(_al_row) j(_al_n)
			drop _al_row
			
			* create count of the number of assertions failed
			gen _al_number_assertions_failed = 0
			label var _al_number_assertions_failed "Total Number of assertions that child failed"
			foreach v of varlist _al_assertion_details* {
				replace _al_number_assertions_failed = _al_number_assertions_failed + 1 if !missing(`v')
			}
			
			order _al_idlist _al_obs_number `idvars' _al_number_assertions_failed
			sort _al_obs_number `idvars'
			compress
			save `assertion_ids_for_review', replace

			export excel using "`excel'.xlsx", firstrow (var) sheet("List of IDs failed assertions", replace) nolabel
		
			*******************************************************************************
			* If the Spreadsheet thas run through assertlist_cleanup 
			* tidy up the variable names
			if `clean' == 1 assertlist_export_ids_clean_up, excel(`excel') sheet(List of IDs failed assertions) `format'
			*******************************************************************************
			
			if "`format'" != "" {
				* Format the excel spreadsheet
				noi di as text "Format excel sheet..."
				describe
				local col `=r(k)'
				local row `=r(N)+1'

				local i 1
				foreach v of varlist * {
					local varname = length("`v'")
					tostring `v', replace format(%21.0g)
					tempvar len
					gen `len'=length(`v')
					summarize `len'
					local varstring =`=`r(max)'+5'
					local uselength `varstring'
					if `varname' > `varstring' local uselength `=`varname'+2'
					local maxlength 20
					if `varname' > 20 local maxlength `varname'
					local m`i'=min(`uselength',`maxlength')
					drop `len'
					local ++i
				}
				
				* Now format the excel
				mata: b = xl()
				mata: b.load_book("`excel'.xlsx")
				mata: b.set_mode("open")
				mata: b.set_sheet("List of IDs failed assertions")
				
				
				* Create a bold font
				mata: bold_font = b.add_fontid()
				mata: b.fontid_set_font(bold_font, "Calibri", 11, "black")
				mata: b.fontid_set_font_bold(bold_font, "on" )
				mata: b.fontid_set_font_italic(bold_font, "off" )  

				mata assertlist_header = b.add_fmtid()
				mata: b.fmtid_set_fontid(assertlist_header, bold_font)
				mata: b.fmtid_set_fill_pattern(assertlist_header, "solid","lightgray")
				mata: b.fmtid_set_horizontal_align(assertlist_header, "left")
				mata: b.fmtid_set_text_wrap(assertlist_header, "on")
				
				mata: b.set_fmtid(1,(1,`col'),assertlist_header)
				
				forvalues i = 1/`col' {
					mata format_width_`m`i'' = b.add_fmtid()
					mata: b.fmtid_set_text_wrap(format_width_`m`i'', "on")
					mata: b.fmtid_set_column_width(format_width_`m`i'',`i',`i', `m`i'')
					mata: b.fmtid_set_horizontal_align(format_width_`m`i'', "left")
					mata: b.set_fmtid((2,`row'),`i',format_width_`m`i'')
				}
				mata b.close_book()	
			}
		}
	}
end

********************************************************************************
********************************************************************************
******	Rename Excel Variables if Assertlit_cleanup has already ran		   *****
********************************************************************************
********************************************************************************
capture program drop assertlist_export_ids_clean_up
program define assertlist_export_ids_clean_up

	qui {
	    
		syntax,  EXCEL(string asis) SHEET(string asis) [FORMAT]
	    
		* Put the new variable name into excel file
		putexcel set "`excel'.xlsx", modify sheet("`sheet'") 
		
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
			
			mata: st_local("xlcolname", invtokens(numtobase26(`n')))
			putexcel `xlcolname'1 = "`header'"
			local ++n
		}
	}
end