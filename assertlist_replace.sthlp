{smcl}
{* *! version 1.11 22Dec2026}{...}
{vieweralsosee "[D] assert" "mansection D assert"}{...}
{viewerjumpto "Syntax" "assertlist_replace##syntax"}{...}
{viewerjumpto "Description" "assertlist_replace##description"}{...}
{viewerjumpto "Examples" "assertlist_replace##examples"}{...}
{viewerjumpto "Names used by the program" "assertlist_replace##names"}{...}
{title:Title}

{phang}
{bf:assertlist_replace} {hline 2} Pulls all populated corrected variable values from {it:fix} worksheets within an {help assertlist} spreadsheet and puts them in a .do file as replace
statements.

{marker syntax}{...}
{title:Syntax}
{p 8 16 2}
{opt assertlist_replace}{cmd:,}   {it:{help assertlist_replace##excel:EXCEL}}(string) [ {it:{help assertlist_replace##dofile:DOFILE}}(string)
{it:{help assertlist_replace##date:DATE}}(string) {it:{help assertlist_replace##reviewer:REVIEWER}}(string) 
{it:{help assertlist_replace##comments:COMMENTS}}(string) {it:{help assertlist_replace##dataset1:DATASET1}}(string)
{it:{help assertlist_replace##dataset2:DATASET2}}(string)]
{p_end}

{synoptline}
{p2colreset}{...}
{p 4 6 2}

{marker description}{...}
{title:Description}

{pstd} {cmd:assertlist_replace} is a companion for the {help assertlist} or {help assertlist_cleanup} commands. {cmd:assertlist} lists observations that contradict an 
	assert command and provides details around WHICH rows failed the assertion, and HOW. {cmd:assertlist_cleanup} takes the excel output from {cmd:assertlist} and adds user friendly
column titles and formatting.{p_end}

{pstd} {cmd: assertlist_replace} is to be used after the user has reviewed each failed assertion and added the appropriate values to the {it:correct} columns in the 
	{cmd:assertlist} or {cmd: assertlist_cleanup} excel file. This program then puts each populated value in a replace statement from all {help assertlist##fix:FIX} tabs 
	directly into a .do file. Comments are added to show the sheetname, failed assertion and tag for each replace statement.
	{p_end}

{pstd} {cmd: assertlist_replace} also looks across all tabs for duplicate and conflicting values based on the {help assertlist##idlist:IDLIST} provided in the original assertlist command. 
	Duplicate statements are noted above the replace command so if a value needs to be changed the user knows how many other lines will also need to be updated. 
	Conflicting statements are commented out and put at the bottom of the .do file for review. The user will need to review each line and select the appropriate value by removing the
{bf:*} before the replace statement.
	{p_end} 
{pstd} {cmd:assertlist_replace} can only be used if the {help assertlist##excel:EXCEL} and {help assertlist##fix:FIX} options were specified while running {cmd:assertlist}. 
	If the output file does not exist, the program will exit immediately. 
	{p_end}

{pstd} It is important to note that {cmd:assertlist_replace} ignores empty cells and cells that hold only spaces. To change a value to {it:missing} 
	populate the appropriate cell in the excel file with {bf:"!MISSING!"}, in upper or lower case. This should be used for both string and numeric variables. 
	{cmd:assertlist_replace} will maintain the original variable value type. {p_end}

{pstd} Each replace statement finds its row with the {help assertlist##idlist:IDLIST} variables. If {cmd:assertlist} was run without {cmd:IDLIST}, 
the statement uses the row number, as in {cmd:if _n == 5}. In that case {cmd:DATASET1} must have the same rows in the same order 
as the dataset that was in memory when {cmd:assertlist} ran. The .do file repeats this warning. {p_end}

{pstd} {bf:Dates and times:} Type them the usual way in Excel, in any of its date formats. {cmd:assertlist_replace} writes the number that Stata uses for the variable, 
in days for %td or in milliseconds for %tc. If you type only a date for a %tc variable, the time is midnight. If the cell holds text, 
type the month in letters, such as {cmd:06/Jan/2025} or {cmd:06/Jan/2025 15:30:00}. For months, quarters and other dates that do not count days, 
type the number that Stata uses. {p_end}

{pstd} Specify {cmd:DATASET1} when you correct dates. The program looks there for the format of the variable. Without {cmd:DATASET1}, it uses the way 
{cmd:assertlist} wrote the original value, which does not help if the original value was missing. {p_end}

{pstd} If a corrected value cannot be used, such as a date with a time for a %td variable, or text or a date for a variable that holds other numbers, 
the replace statement is commented out with the reason, 
and a message is shown. {p_end}

{pstd} {bf:Zeros at the beginning:} Excel changes 0005 to 5, unless the cell has the text format. If the {it:fix} sheet was made with {cmd:FORMAT}, the yellow 
cells for string variables have it. In other cells, such as an ID in a row you add by hand, choose the Text format before you type, or type an apostrophe first: {cmd:'0005}. 
If Excel stored a number for a string variable or a string ID, the .do file has a note above the statement that begins with {cmd:Check}. {p_end}

{pstd} You can add your own columns, such as notes, to the right of the columns on a {it:fix} sheet. {cmd:assertlist_replace} ignores them. {p_end}

{pstd} You can add a row to a {it:fix} sheet by hand. Fill in the {cmd:IDLIST} variables, the name of the variable and the correct value. 
If you leave the value type blank, {cmd:assertlist_replace} looks it up in {cmd:DATASET1}. If you do not specify {cmd:DATASET1}, 
or the program cannot find the file or the variable, fill in the value type yourself for a string variable, such as {cmd:str10}. 
Otherwise the replace statement will not have quotation marks. {p_end}

{pstd} If a row has a corrected value but all of its {cmd:IDLIST} variables are blank, or the name of the variable is blank, the replace statement is commented out. {p_end}

{pstd} The dataset in memory is not changed. {p_end}
	   
{pstd} {cmd:assertlist_replace} requires Stata 16 or later. {p_end}

{hline}

{title:Required Input} 

{marker excel}
{pstd} {bf: EXCEL} - Name of the {cmd:Excel} workbook that holds the {cmd:assertlist}/{cmd:assertlist_cleanup} output with replace values. {p_end}
{pmore} {it:*See {help assertlist_replace##note:NOTE}  for additional information regarding {cmd:EXCEL}.}

{title:Optional Input} 
{marker dofile}
{pstd} {bf:DOFILE} - Name for .do file that will contain all the replace statements. {p_end}
{pmore}	This option allows the user to specify the name of the .do file. If {cmd:DOfile} is not provided, the default name is {bf:replacement_commands}. 
(You do not need to include the characters .do in the {cmd:DOfile} option.){p_end}
{pmore}	{bf:If the .do file already exists, it is replaced,} including any lines that you edited, such as to settle a conflict. 
To keep an edited file, specify a different name. If the workbook has no corrected values, no .do file is written and an older file 
with the same name is not changed. {p_end}
{pmore} {it:*See {help assertlist_replace##note:NOTE} for additional information regarding {cmd:DOfile}.} {p_end}
{marker date}
{pstd} {bf:DATE} - User can optionally specify the date when the review occurred, and this program will include it in a comment at the top of the .do file for documentation purposes. {p_end}
{marker reviewer}
{pstd} {bf:REVIEWER} - Name of person(s) who reviewed failed assertions and added correct values to spreadsheet. Included at the top of the .do file for documentation purposes. {p_end}
{marker comments}
{pstd} {bf:COMMENTS} - Additional notes user would like added to the top of the .do file.{p_end}
{marker dataset1}
{pstd} {bf:DATASET1} - Name of the original dataset used with {cmd:assertlist} command. This is auto-populated into a {cmd:use} command in the .do file above the replace statements.
It is also used to look up the format of dates, and the value type for rows you add by hand.{p_end}
{pmore} {it:*See {help assertlist_replace##note:NOTE} for additional information regarding {cmd:DATASET1}.} {p_end} 
{marker dataset2}
{pstd} {bf:DATASET2} - Name for the new dataset that will contain the changes from the replace commands. If not populated, default value is {bf:dataset_with_replaced_values}. 
It cannot be the same file as {cmd:DATASET1}. {p_end}
{pmore} {it:*See {help assertlist_replace##note:NOTE} for additional information regarding {cmd:DATASET2}.} {p_end}

{marker note}	   
{pstd} {bf:NOTE: The input for {it:EXCEL}, {it:DOFILE}, {it:DATASET1} and {it:DATASET2} can include just the file name (goes to current folder) or a folder} 
        {bf: path and file name. Do {it:NOT} include double quotes around the path and filename for output excel file. You do not need to include the extensions .xlsx, .dta or .do. }{p_end}

{hline}

{marker examples}{...}
{title:Examples}

{pstd} Save a copy of Stata's auto dataset with two typing errors, and send the unexpected values to a workbook {p_end}
{phang2}{cmd:. sysuse auto, clear}{p_end}
{phang2}{cmd:. replace mpg = 220 if make == "AMC Concord"}{p_end}
{phang2}{cmd:. replace price = 47490 if make == "AMC Pacer"}{p_end}
{phang2}{cmd:. save auto_errors, replace}{p_end}
{phang2}{cmd:. assertlist inrange(mpg, 10, 45), excel(auto_fix) sheet(checks) fix format idlist(make) checklist(mpg)}{p_end}
{phang2}{cmd:. assertlist price < 16000, excel(auto_fix) sheet(checks) fix format idlist(make) checklist(price)}{p_end}

{pstd} Open auto_fix.xlsx and type the correct values in the yellow cells of the sheet {it:checks_fix}: 22 for the AMC Concord and 4749 for the AMC Pacer. These commands do the 
same thing. {p_end}
{phang2}{cmd:. putexcel set auto_fix.xlsx, modify sheet(checks_fix)}{p_end}
{phang2}{cmd:. putexcel J2 = 22}{p_end}
{phang2}{cmd:. putexcel J3 = 4749}{p_end}
{phang2}{cmd:. putexcel close}{p_end}

{pstd} Turn the corrections into a .do file. Read it, and then run it. {p_end}
{phang2}{cmd:. assertlist_replace, excel(auto_fix) dofile(auto_corrections) dataset1(auto_errors) dataset2(auto_corrected)}{p_end}
{phang2}{cmd:. type auto_corrections.do}{p_end}
{phang2}{cmd:. do auto_corrections.do}{p_end}

{pstd} Add notes to the top of the .do file {p_end}
{phang2}{cmd:. assertlist_replace, excel(auto_fix) dofile(auto_corrections_notes) dataset1(auto_errors) dataset2(auto_corrected)}
{cmd:reviewer(A. Reviewer) date(2026-12-22) comments(Compared with the original dataset)}{p_end}

{marker names}{...}
{title:Names used by the program}

{pstd} {cmd:assertlist_replace} does not leave any global macros or Mata objects behind. While it runs, it uses the file handle {cmd:replacement} and the postfile {cmd:al_post_handle}. 
If you have a file or postfile open with one of those names, the program closes it. {p_end}

{hline}

{title:Authors}
{p}

Mary Kay Trimner & Dale Rhoda, Biostat Global Consulting

Email {browse "mailto:Dale.Rhoda@biostatglobal.com":Dale.Rhoda@biostatglobal.com}

{pstd} Biostat Global Consulting created three additional programs that go along with {cmd:assertlist_replace} : {p_end}
{pstd} {help assertlist} : Initial program that must be run prior to running {cmd:assertlist_replace}. {p_end}
{pmore} {cmd:Assertlist} - List observations that contradict an assert command. {p_end}
{pstd} {help assertlist_cleanup} : Optional program that can be run prior to running {cmd:assertlist_replace}. {p_end}
{pmore}{cmd:Assertlist_cleanup} - Cleans up excel file generated by assertlist. {p_end}
{pstd} {help assertlist_export_ids} - Provides a high level overview of results by creating a new excel tab within the assertion spreadsheet. 
				  This tab has a single row for each dataset row that failed 1 or more assertions with columns showing which assertions they failed. {p_end}
{pmore3}{bf: NOTE:To be run after {cmd:assertlist}/{cmd:assertlist_cleanup}}. {p_end}


{title:See Also}
{help assert}
{help assertlist}
{help assertlist_cleanup}
{help assertlist_export_ids}
