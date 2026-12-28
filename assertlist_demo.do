* Demonstration of assertlist, assertlist_cleanup, assertlist_export_ids and assertlist_replace
* Mary Kay Trimner & Dale Rhoda, Biostat Global Consulting
*
* 2021-03-31  First version, using Stata's auto dataset
* 2026-12-22  Rewritten by Claude for D Rhoda
* 2026-12-28  Added the column Note to Part 4, and Part 9 about REVIEWED
*
* Requires Stata 16 or later.
*
* BEFORE YOU RUN THIS: use -cd- to move to an empty folder. The demo writes several files there.
* All of their names begin with al_demo.
*
* Parts 1 to 7 use Stata's auto dataset. Parts 8 and 9 use a small invented survey dataset to
* show ID codes with leading zeros, IDs made of two variables, dates, and data that arrive twice.
* Run the parts in order the first time, because some parts use files from earlier parts.
*
*   Part 0  Remove old files
*   Part 1  Listing the rows that do not meet an assertion
*   Part 2  Missing values, and writing a good assertion
*   Part 3  Sending the results to Excel
*   Part 4  Correcting data, from beginning to end
*   Part 5  More about corrections
*   Part 6  One list of every row that needs attention
*   Part 7  What the programs refuse to do
*   Part 8  Survey data: ID codes and dates
*   Part 9  Data that are delivered more than once

version 16
clear all

********************************************************************************
* Part 0. Remove files left by an earlier run of this demo
********************************************************************************
foreach ext in xlsx do dta {
	local files : dir "." files "al_demo*.`ext'"
	foreach f of local files {
		erase "`f'"
	}
}

********************************************************************************
* Part 1. Listing the rows that do not meet an assertion
********************************************************************************
sysuse auto, clear

* We expect every car to have a price under $15,900. Stata's assert command tells you HOW MANY
* rows are different. It stops with an error, so we use -capture noisily- to continue.
capture noisily assert price < 15900

* assertlist tells you WHICH rows are different. By default it shows the row numbers.
assertlist price < 15900

* Use LIST to see other variables
assertlist price < 15900, list(make price)

* Use IDLIST to name the variable or variables that identify a row
assertlist price < 15900, idlist(make) list(price)

* If every row passes, nothing is listed
assertlist price < 16000, list(make price)

* Use IF or IN to check only some of the rows
assertlist headroom <= 3 if length <= 180, list(make headroom length)
assertlist mpg < 30 in 1/40, list(make mpg)

* An assertion can use any Stata expression
assertlist inlist(foreign, 0, 1), list(make foreign)
assertlist inrange(mpg, 12, 40), list(make mpg)

********************************************************************************
* Part 2. Missing values, and writing a good assertion
********************************************************************************
sysuse auto, clear

* Five cars have no value for rep78, the repair record
tab rep78, missing
assertlist !missing(rep78), list(make rep78)

* In a comparison, Stata treats a missing value as larger than any number.
* So the five cars are listed here, because missing is not less than 5 ...
assertlist rep78 < 5, list(make rep78)

* ... but they are NOT listed here, because missing is greater than 2
assertlist rep78 > 2, list(make rep78)

* It is good practice to say what you want to happen to missing values
assertlist rep78 > 2 & !missing(rep78), list(make rep78)	// list them
assertlist rep78 < 5 if !missing(rep78), list(make rep78)	// leave them out

* It is also good practice to state a condition, not just the name of a variable.
* foreign is 0 or 1, so this runs. It lists the 52 domestic cars, but the purpose is not clear:
*   assertlist foreign
* This says what is meant:
assertlist foreign == 1 if inlist(make, "Audi 5000", "BMW 320i", "Buick Opel"), list(make foreign)

* rep78 has values such as 3, which is not true, false or missing, so this stops with an error
capture noisily assertlist rep78

********************************************************************************
* Part 3. Sending the results to Excel
********************************************************************************
sysuse auto, clear

* Use EXCEL and SHEET to save the results in a workbook.
* Use TAG to add a note for the person who will read it.
assertlist price < 15900, excel(al_demo_part3) sheet(high values) idlist(make) list(price) ///
	tag(Price seems very high)

* Results from several assertions can go to the same sheet. Here the second assertion lists a
* different variable, so a new column is added on the right.
assertlist mpg < 40, excel(al_demo_part3) sheet(high values) idlist(make) list(mpg) ///
	tag(MPG seems very high)

* If every row passes, the summary sheet records it and no other sheet is made
assertlist gear_ratio < 4, excel(al_demo_part3) sheet(not made) idlist(make) list(gear_ratio)

* If you leave out SHEET, the sheet is named with the number of the assertion, here 4
assertlist !missing(rep78), excel(al_demo_part3) idlist(make) list(rep78)

* The sheet Assertlist_Summary has one row for each assertion, whether or not any row failed
preserve
import excel using al_demo_part3.xlsx, sheet(Assertlist_Summary) firstrow clear
list _al_check_sequence _al_assertion_syntax _al_total _al_number_passed _al_number_failed _al_sheet, noobs
restore

* assertlist_cleanup gives the columns friendlier names. These options are also used here:
*   NAME		makes a copy, so the original workbook stays as it is
*   FORMAT		adds colors and column widths
*   SIMPLIFY	hides four columns of the summary sheet. It works only with FORMAT.
*   IDSORT		sorts each sheet by the IDLIST variables
* You can also use FORMAT with assertlist itself. It takes extra time, so if you have many
* assertions you may prefer to use it once, here.
assertlist_cleanup, excel(al_demo_part3) name(al_demo_part3_clean) format simplify idsort

* Open al_demo_part3.xlsx and al_demo_part3_clean.xlsx to compare them.

* After a workbook has been cleaned, you cannot add new results to it
capture noisily assertlist trunk < 22, excel(al_demo_part3_clean) sheet(more) idlist(make)

********************************************************************************
* Part 4. Correcting data, from beginning to end
********************************************************************************
* Keep a copy of the auto dataset, so we can check our corrections at the end.
* Then make a copy with three typing errors.
sysuse auto, clear
save al_demo_auto_original, replace
replace mpg 	= 220 	if make == "AMC Concord"		// extra zero; the right value is 22
replace price 	= 47490 if make == "AMC Pacer"			// extra zero; the right value is 4749
replace weight 	= 2310 	if make == "Pont. Grand Prix"	// digits swapped; the right value is 3210
save al_demo_auto_errors, replace

* Step 1. Send the rows to a workbook where someone can correct them.
*   FIX			adds a yellow cell for the correct value of each CHECKLIST variable.
*   			It also adds _fix to the name of the sheet, so this one will be named checks_fix.
*   CHECKLIST	the variables that may need a correction
*   IDLIST		the variables that will be used to find the row again
assertlist inrange(mpg, 10, 45), excel(al_demo_part4) sheet(checks) fix format ///
	idlist(make) checklist(mpg) tag(MPG should be 10 to 45)

assertlist price < 16000, excel(al_demo_part4) sheet(checks) fix format ///
	idlist(make) checklist(price) tag(Price should be under 16000)

* If this one fails, either weight or length could be wrong, so CHECKLIST has both
assertlist weight > 3000 if length > 200, excel(al_demo_part4) sheet(checks) fix format ///
	idlist(make) checklist(weight length) tag(Long cars should weigh over 3000 pounds)

* Step 2. Clean up a copy of the workbook, and sort it by make. This also adds an empty column
* named Note on the right, where the reviewer can type anything about the row.
assertlist_cleanup, excel(al_demo_part4) name(al_demo_part4_clean) format idsort

* Step 3. Someone looks up the right values and types them in the yellow cells.
* You would do this in Excel. Here we use putexcel so the demo can continue.
* Row 2 is the AMC Concord, row 3 is the AMC Pacer and row 4 is the Pont. Grand Prix.
* Column K holds the correct value of the first CHECKLIST variable. Column O is for the second.
* We leave O4 empty, because the length of the Pont. Grand Prix is right.
putexcel set al_demo_part4_clean.xlsx, modify sheet(checks_fix)
putexcel K2 = 22		// mpg
putexcel K3 = 4749		// price
putexcel K4 = 3210		// weight
putexcel P4 = "Two digits had changed places"	// Note
putexcel close

* Step 4. Turn the corrections into a do-file. Nothing in the data changes yet.
*   DATASET1	the dataset to correct
*   DATASET2	the name for the corrected copy
* The last three options are notes that will appear at the top of the do-file.
assertlist_replace, excel(al_demo_part4_clean) dofile(al_demo_part4_corrections) ///
	dataset1(al_demo_auto_errors) dataset2(al_demo_auto_corrected) ///
	reviewer(A. Reviewer) date(2026-12-22) comments(Values compared with the original auto dataset)

* Step 5. Read the do-file before you run it. Each correction is listed with the assertion
* that led to it. The note is right above the correction of the Pont. Grand Prix.
type al_demo_part4_corrections.do

* Step 6. Run it. The corrected data are now in memory.
do al_demo_part4_corrections.do

* Step 7. Run the assertions again. Nothing is listed, because every row passes.
assertlist inrange(mpg, 10, 45)
assertlist price < 16000
assertlist weight > 3000 if length > 200

* Compare the corrected data with the original auto dataset. cf finds no differences.
cf _all using al_demo_auto_original

********************************************************************************
* Part 5. More about corrections
********************************************************************************
use al_demo_auto_errors, clear

* Suppose two people review different sheets, and some of the same cars are in both
local out excel(al_demo_part5) fix format idlist(make)
assertlist inrange(mpg, 10, 45), 	`out' sheet(first) 	checklist(mpg)
assertlist price < 16000, 			`out' sheet(first) 	checklist(price)
assertlist price < 16000, 			`out' sheet(second) checklist(price)
assertlist inrange(mpg, 10, 45), 	`out' sheet(second) checklist(mpg rep78)

* Sheet first_fix: row 2 is the AMC Concord (mpg) and row 3 is the AMC Pacer (price)
putexcel set al_demo_part5.xlsx, modify sheet(first_fix)
putexcel K2 = 22						// mpg
putexcel K3 = 4749						// price
* You can add a row by hand. Fill in the ID, the variable name and the correct value.
putexcel D4 = "Buick Opel"
putexcel H4 = "rep78"
putexcel K4 = 3
* This row has no variable name, so the correction cannot be used
putexcel D5 = "Dodge Colt"
putexcel K5 = 4
putexcel close

* Sheet second_fix: row 2 is the AMC Pacer (price) and row 3 is the AMC Concord (mpg, rep78)
putexcel set al_demo_part5.xlsx, modify sheet(second_fix)
putexcel K2 = 4794						// a CONFLICT: the other reviewer typed 4749
putexcel K3 = 22						// a DUPLICATE: the other reviewer also typed 22
putexcel O3 = "!MISSING!"				// change rep78 to missing
putexcel close

assertlist_replace, excel(al_demo_part5) dofile(al_demo_part5_corrections) ///
	dataset1(al_demo_auto_errors) dataset2(al_demo_auto_part5)

* In the do-file:
*  - the duplicate is written once for each sheet, with a comment
*  - the conflict is commented out at the bottom. Remove the * from the value you choose.
*    "Row" there is the number of the row in Excel.
*  - the correction with no variable name is commented out
type al_demo_part5_corrections.do
do al_demo_part5_corrections.do

* The AMC Pacer still has a price of 47490, because nobody has settled the conflict
list make mpg price rep78 if inlist(make, "AMC Concord", "AMC Pacer", "Buick Opel", "Dodge Colt"), noobs

* If nobody has typed anything, assertlist_replace says so and makes no do-file
assertlist_replace, excel(al_demo_part4) dofile(al_demo_not_made)

* Sometimes a value is unusual but right. Type OK in column G if you confirmed it against the
* source record, or UNABLE if you could not check the source record. FORMAT makes these cells
* light blue. assertlist_replace makes no replace statement for these rows. It lists them as
* comments in the do-file and counts them at the top.
use al_demo_auto_original, clear
assertlist price < 14000, excel(al_demo_part5_review) sheet(price) fix format ///
	idlist(make) checklist(price) tag(Price seems high)
putexcel set al_demo_part5_review.xlsx, modify sheet(price_fix)
putexcel G2 = "OK"
putexcel G3 = "UNABLE"
putexcel close
assertlist_replace, excel(al_demo_part5_review) dofile(al_demo_part5_review) ///
	dataset1(al_demo_auto_original) dataset2(al_demo_auto_reviewed)
type al_demo_part5_review.do

* If you use FIX without IDLIST, the corrections use the row number (_n). That works only if
* the dataset has the same rows in the same order when you run the do-file.
use al_demo_auto_errors, clear
assertlist inrange(mpg, 10, 45), excel(al_demo_part5_no_ids) sheet(mpg) fix checklist(mpg)
putexcel set al_demo_part5_no_ids.xlsx, modify sheet(mpg_fix)
putexcel J2 = 22
putexcel close
assertlist_replace, excel(al_demo_part5_no_ids) dofile(al_demo_part5_no_ids) ///
	dataset1(al_demo_auto_errors) dataset2(al_demo_auto_part5_no_ids)
type al_demo_part5_no_ids.do

********************************************************************************
* Part 6. One list of every row that needs attention
********************************************************************************
sysuse auto, clear

* The values in the auto dataset are probably right, but suppose we want someone to look again
* at the highest values
assertlist mpg < 40, 	excel(al_demo_part6) sheet(mpg) 	idlist(make) list(mpg) 		tag(MPG seems very high)
assertlist trunk < 22, 	excel(al_demo_part6) sheet(trunk) 	idlist(make) list(trunk) 	tag(Trunk seems very large)
assertlist rep78 < 5 if !missing(rep78), ///
						excel(al_demo_part6) sheet(rep78) 	idlist(make) list(rep78) 	tag(Repair record is the highest value)

* assertlist_export_ids adds a sheet with one row for each car that failed any assertion.
* The VW Diesel failed two. With this list, you can check both values at the same time.
* All results in the workbook must come from the same dataset, in the same order.
assertlist_export_ids, excel(al_demo_part6) format

* Here are the cars that failed more than one assertion
preserve
import excel using al_demo_part6.xlsx, sheet("List of IDs failed assertions") firstrow clear
list make _al_number_assertions_failed _al_assertion_details1 _al_assertion_details2 ///
	if _al_number_assertions_failed > 1, noobs
restore

* You can run it before or after assertlist_cleanup. If you add more assertions, run it again.
* The new list takes the place of the old one.

********************************************************************************
* Part 7. What the programs refuse to do
********************************************************************************
sysuse auto, clear

* Each of these stops with return code 99 and a message, and writes nothing.
* We use -capture noisily- so the demo can continue.

* The assertion must be true, false or missing in every row
capture noisily assertlist mpg, excel(al_demo_part7) sheet(a)
capture noisily assertlist make, excel(al_demo_part7) sheet(a)

* The assertion must be something Stata can evaluate
capture noisily assertlist no_such_variable == 1, excel(al_demo_part7) sheet(a)

* FIX needs CHECKLIST
capture noisily assertlist mpg < 40, excel(al_demo_part7) sheet(a) fix idlist(make)

* You cannot type a sheet name that ends in _fix. FIX adds that ending for you.
capture noisily assertlist mpg < 40, excel(al_demo_part7) sheet(a_fix) idlist(make)

* Assertlist_Summary is kept for the summary
capture noisily assertlist mpg < 40, excel(al_demo_part7) sheet(Assertlist_Summary) idlist(make)

* Every assertion on a sheet must use the same IDLIST. With FIX, LIST must be the same too.
* This sheet was made in Part 3 with idlist(make).
capture noisily assertlist trunk < 22, excel(al_demo_part3) sheet(high values) idlist(make price)

********************************************************************************
* Part 8. Survey data: ID codes and dates
********************************************************************************
* Six invented children from a household vaccination survey. No real people are included.
clear
input str4 hhid byte line str10 district str9(dob_text penta1_text penta2_text)
"0107" 2 "North" "11jan2025" "22feb2025" "24mar2025"
"0107" 3 "North" "21jan2025" "04mar2025" "03apr2025"
"0114" 2 "North" "31jan2025" "17mar2025" "17apr2024"
"0121" 1 "South" "10feb2025" "28mar2025" "25apr2025"
"0121" 4 "South" "20feb2025" ""          "06may2025"
"0128" 2 "South" "02mar2025" "14apr2025" "14may2025"
end
foreach v in dob penta1 penta2 {
	gen int `v' = date(`v'_text, "DMY")
	format %td `v'
	drop `v'_text
}
save al_demo_survey, replace
list, noobs sepby(hhid)

* IDs MADE OF TWO VARIABLES. Two children can live in the same household, so it takes both hhid
* and line to identify a child. If you give hhid alone, assertlist shows a warning and continues.
* The first dose is not recorded for the child in household 0121, line 4, so we use IF to leave
* out children with a missing date.
assertlist penta2 > penta1 if !missing(penta1, penta2), idlist(hhid) list(penta1 penta2)
assertlist penta2 > penta1 if !missing(penta1, penta2), idlist(hhid line) list(penta1 penta2)

* DATES can be used in LIST and CHECKLIST. They appear in the workbook as text, such as
* 17/Apr/2024.
assertlist penta2 > penta1 if !missing(penta1, penta2), excel(al_demo_part8) sheet(doses) ///
	fix format idlist(hhid line) checklist(penta1 penta2) tag(Second dose should be after the first)

* A date cannot be an ID, because the corrections could not use it to find the row
capture noisily assertlist penta2 > penta1 if !missing(penta1, penta2), idlist(hhid dob)

* If you need a date to identify rows, make a copy without the date format
gen double id_dob = dob
assertlist penta2 > penta1 if !missing(penta1, penta2), idlist(hhid id_dob) list(dob)

* Correct a date. With two ID variables, column L is for the first CHECKLIST variable and
* column P is for the second. In Excel you would simply type the date.
putexcel set al_demo_part8.xlsx, modify sheet(doses_fix)
putexcel P2 = (td(17apr2025)), asdate	// penta2; the year was wrong

* Add a row to correct a TEXT variable. assertlist_replace looks in DATASET1 to learn that
* district holds text, so it puts quotation marks around the new value. If you do not specify
* DATASET1, fill in the type too, such as str10. The type column is just to the right of the
* variable name, and FORMAT hides it.
putexcel D3 = "0128"
putexcel E3 = 2
putexcel I3 = "district"
putexcel L3 = "East"
putexcel close

assertlist_replace, excel(al_demo_part8) dofile(al_demo_part8_corrections) ///
	dataset1(al_demo_survey) dataset2(al_demo_survey_corrected)

* hhid keeps its leading zeros, and the date is written as the number Stata uses for it
type al_demo_part8_corrections.do
do al_demo_part8_corrections.do
list, noobs sepby(hhid)

********************************************************************************
* Part 9. Data that are delivered more than once
********************************************************************************
* In many surveys the data arrive several times, with more children each time. A value that was
* reviewed once should not have to be reviewed again, unless it changes.
use al_demo_survey, clear

* ROUND 1. The first dose was due at 42 days of age. List the children who were older.
assertlist penta1 - dob <= 42 if !missing(penta1, dob), excel(al_demo_part9_round1) sheet(late) ///
	fix format idlist(hhid line) checklist(dob penta1) tag(First dose after 42 days of age)
assertlist_cleanup, excel(al_demo_part9_round1) format

* The reviewer types the results in Excel. Column H is for OK or UNABLE, and column Q is Note.
putexcel set al_demo_part9_round1.xlsx, modify sheet(late_fix)
putexcel H2 = "OK"
putexcel Q2 = "Both dates match the card"
putexcel H3 = "UNABLE"
putexcel Q3 = "Nobody was at home on two visits"
putexcel H4 = "OK"
putexcel close

* The do-file from assertlist_replace lists these rows and their notes in comments
assertlist_replace, excel(al_demo_part9_round1) dofile(al_demo_part9_round1) ///
	dataset1(al_demo_survey) dataset2(al_demo_survey_round1)
type al_demo_part9_round1.do

* ROUND 2. The second delivery has one more child. Also, one date of birth is different now:
* the child in household 0128.
use al_demo_survey, clear
set obs 7
replace hhid 	= "0135" 			in 7
replace line 	= 3 				in 7
replace district = "South" 			in 7
replace dob 	= td(12mar2025) 	in 7
replace penta1 	= td(30apr2025) 	in 7
replace penta2 	= td(30may2025) 	in 7
replace dob 	= td(01mar2025) 	if hhid == "0128"
save al_demo_survey_round2, replace

* REVIEWED names the earlier workbook. Children who were marked OK or UNABLE there are not listed
* again if the assertion, the IDs and the values are the same. So two of the three children from
* round 1 are left out. The child in household 0128 is listed again, because a value changed.
assertlist penta1 - dob <= 42 if !missing(penta1, dob), excel(al_demo_part9_round2) sheet(late) ///
	fix format idlist(hhid line) checklist(dob penta1) tag(First dose after 42 days of age) ///
	reviewed(al_demo_part9_round1)

* On the summary sheet, _al_number_failed counts every child who does not meet the assertion.
* _al_number_reviewed says how many of those are not listed because they were reviewed earlier.
preserve
import excel using al_demo_part9_round2.xlsx, sheet(Assertlist_Summary) firstrow clear
list _al_total _al_number_passed _al_number_failed _al_number_reviewed, noobs abbreviate(20)
import excel using al_demo_part9_round2.xlsx, sheet(late_fix) firstrow clear
list hhid line _al_original_var_1 _al_original_var_2, noobs abbreviate(20)
restore

* ROUND 3. Name the workbooks from ALL earlier rounds, because the children who were left out of
* round 2 are not in that workbook. Suppose both children in round 2 were marked OK. If the data
* are the same in round 3, nobody is listed.
putexcel set al_demo_part9_round2.xlsx, modify sheet(late_fix)
putexcel H2 = "OK"
putexcel H3 = "OK"
putexcel close
assertlist penta1 - dob <= 42 if !missing(penta1, dob), excel(al_demo_part9_round3) sheet(late) ///
	fix format idlist(hhid line) checklist(dob penta1) tag(First dose after 42 days of age) ///
	reviewed(al_demo_part9_round1 al_demo_part9_round2)

* See the help files for details:
*   help assertlist
*   help assertlist_cleanup
*   help assertlist_export_ids
*   help assertlist_replace
