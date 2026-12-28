{smcl}
{* *! version 1.14 28Dec2026}{...}
{vieweralsosee "[D] assert" "mansection D assert"}{...}
{viewerjumpto "Syntax" "assertlist_replace##syntax"}{...}
{viewerjumpto "Description" "assertlist_replace##description"}{...}
{viewerjumpto "Limitations" "assertlist_replace##limitations"}{...}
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
{bf:*} before the replace statement. The .do file shows the sheet and the Excel row of each one.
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

{marker review}{...}
{pstd} {bf:Results of the review.} If a row needs no correction, the reviewer can type OK or UNABLE in the column to the left of the first CHECKLIST variable, in upper
or lower case. OK means that the values were confirmed against the source record. UNABLE means that the source record could not be checked. {p_end}

{phang2} - A row with an entry and no correction gets no replace statement. The .do file lists it in a comment, with the IDs, the assertion, the tag, the entry, and
the CHECKLIST variables with their current values. Decimals of {cmd:float} variables are rounded there, and the comment says so, such as {cmd:weight = 175.88 (rounded)}. {p_end}
{phang2} - If the entry is anything else, it does not count as a review. The .do file reports it, and a message is shown. A correction in the same row is used. {p_end}
{phang2} - If a row has a correction and also OK or UNABLE, they contradict each other. The replace statement is commented out with the reason. Remove one of the two from the
workbook and run the program again, or remove the {bf:*} before the statement. {p_end}

{pstd} The Results window and the top of the .do file show how many rows were corrected, confirmed (OK), could not be checked (UNABLE), and were
not reviewed. Rows with another entry, or with a correction that is not used, are counted as {it:Needs attention}. These five numbers add up to all the rows that
{cmd:assertlist} wrote. An observation that failed two assertions has two rows. Rows that you added by hand are counted separately. {p_end}

{marker notes}{...}
{pstd} {bf:Notes.} If a {it:fix} sheet has a column named {bf:Note} or {bf:Notes}, in upper or lower case, to the right of the other columns, the program puts the notes in the .do file.
A note is a comment that begins with {cmd:* Note:}, right above the replace statement. If the row has two corrections, the note is above each one. The note of a row marked OK or
UNABLE is with the results of the review. If a row has a note but no entry and no correction, the note is not in the .do file, and the row counts as not reviewed.
{help assertlist_cleanup} adds a column named {bf:Note}. You can also add it yourself. {p_end}

{pstd} You can add other columns of your own, too. {cmd:assertlist_replace} ignores them. {p_end}

{pstd} You can add a row to a {it:fix} sheet by hand. Fill in the {cmd:IDLIST} variables, the name of the variable and the correct value. 
If you leave the value type blank, {cmd:assertlist_replace} looks it up in {cmd:DATASET1}. If you do not specify {cmd:DATASET1}, 
or the program cannot find the file or the variable, fill in the value type yourself for a string variable, such as {cmd:str10}. 
Otherwise the replace statement will not have quotation marks. {p_end}

{pstd} If a row has a corrected value but all of its {cmd:IDLIST} variables are blank, or the name of the variable is blank, the replace statement is commented out. 
The same happens if you specify {cmd:DATASET1} and it has no variable with that name. {p_end}

{pstd} If every row of a {it:fix} sheet was deleted or emptied, the sheet is skipped. {p_end}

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
To keep an edited file, specify a different name. If the workbook has no corrected values and no results of a review, no .do file is written and an older file 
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

{marker limitations}{...}
{title:Limitations}

{pstd} {bf:Text that begins with an apostrophe,} such as {it:'Ain Defla}. If it is a corrected value, {cmd:assertlist_replace} may stop 
with the error {it:type mismatch} and write no .do file, or write a statement that is not complete. Leave the cell empty and write that 
statement yourself, such as {cmd:replace town = char(39) + "Ain Defla" if id == 5}. If it is the value of an ID variable, the .do file 
has a statement that is not complete and stops there. Use a different ID variable. An apostrophe later in the text, as in {it:Ta'izz}, 
is not a problem. {p_end}

{pstd} {bf:Conflicts between sheets with different IDLISTs are not found.} If the same value of the same row is corrected on two sheets, 
and the sheets have different {cmd:IDLIST}s, the .do file makes both changes and the last one stays. Use the same {cmd:IDLIST} for all 
sheets. {p_end}

{pstd} {bf:Notes typed with a number.} If a corrected value for a numeric variable has a parenthesis, as in {it:25 (per mother)}, it 
goes into the .do file as it is, because it may be a Stata function such as td(06jan2025). The .do file then stops at that line with an 
error, and the corrections after it are not made. Type only the number, and put the note in the column {help assertlist_replace##notes:Note}. {p_end}

{pstd} {bf:TRUE and FALSE.} If you type TRUE or FALSE in Excel for a string variable, the corrected value becomes 1 or 0, with a note 
that begins with {cmd:Check}. Format the cell as text before you type. {p_end}

{pstd} {bf:The same number typed as text in two ways.} If one cell has the text 25 and another has the text 25.0 for the same value, 
they are listed as a conflict. {p_end}

{pstd} {bf:The result of a review in one row and a correction in another.} If an observation failed two assertions, a value can be confirmed in one row and corrected in the
other. The program does not notice this, and uses the correction. {p_end}

{pstd} {bf:Workbooks from before assertlist 2.29} have no column for the result of a review. They can still be used. Rows without a correction are counted as not reviewed. {p_end}

{pstd} {bf:Missing ID values.} The workbook does not show which missing value a numeric ID has, so the statement uses {cmd:missing()}. 
If two rows differ only in that one ID is . and the other is .a, a correction for one of them changes both. {p_end}

{pstd} {bf:Names of ID variables.} If an ID variable is named status, idlist, tif, num_vars, no_id, no_var, have_corrected_value or 
make_corrections, {cmd:assertlist_replace} stops with return code 110. {p_end}

{pstd} {bf:The name of an ID variable also cannot contain {cmd:_al_},} at the beginning or anywhere else, as in {it:child_al_no}. 
{cmd:assertlist_replace} leaves such a variable out of the replace statements, so a correction can also change other rows, and there 
is no message. Rename the variable before you run {help assertlist}. {p_end}

{pstd} {bf:The same assertion with two tags.} If you use the same assertion twice on one sheet with different {cmd:TAG}s, the .do file 
shows only one of the tags. {p_end}

{pstd} {bf:Workbooks that are open or read-only.} Close the workbook in Excel before you run {cmd:assertlist_replace}. Otherwise it 
stops with an error, such as {it:could not be saved}. {p_end}

{pstd} {bf:Quotation marks around file names.} If you put quotation marks around a name in {cmd:EXCEL}, the program stops and says that 
the spreadsheet does not exist, even if it does. {p_end}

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
{phang2}{cmd:. putexcel K2 = 22}{p_end}
{phang2}{cmd:. putexcel K3 = 4749}{p_end}
{phang2}{cmd:. putexcel close}{p_end}

{pstd} Turn the corrections into a .do file. Read it, and then run it. {p_end}
{phang2}{cmd:. assertlist_replace, excel(auto_fix) dofile(auto_corrections) dataset1(auto_errors) dataset2(auto_corrected)}{p_end}
{phang2}{cmd:. type auto_corrections.do}{p_end}
{phang2}{cmd:. do auto_corrections.do}{p_end}

{pstd} Add notes to the top of the .do file {p_end}
{phang2}{cmd:. assertlist_replace, excel(auto_fix) dofile(auto_corrections_notes) dataset1(auto_errors) dataset2(auto_corrected)}
{cmd:reviewer(A. Reviewer) date(2026-12-22) comments(Compared with the original dataset)}{p_end}

{pstd} If the price of the AMC Pacer had been right, the reviewer would have left K3 empty and typed OK in G3 {p_end}
{phang2}{cmd:. putexcel set auto_fix.xlsx, modify sheet(checks_fix)}{p_end}
{phang2}{cmd:. putexcel G3 = "OK"}{p_end}
{phang2}{cmd:. putexcel K3 = ""}{p_end}
{phang2}{cmd:. putexcel close}{p_end}
{phang2}{cmd:. assertlist_replace, excel(auto_fix) dofile(auto_corrections_ok) dataset1(auto_errors) dataset2(auto_corrected)}{p_end}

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
