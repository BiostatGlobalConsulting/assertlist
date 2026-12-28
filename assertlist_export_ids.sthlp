{smcl}
{* *! version 1.13 28Dec2026}{...}
{vieweralsosee "[D] assert" "mansection D assert"}{...}
{viewerjumpto "Syntax" "assertlist_export_ids##syntax"}{...}
{viewerjumpto "Description" "assertlist_export_ids##description"}{...}
{viewerjumpto "Limitations" "assertlist_export_ids##limitations"}{...}
{viewerjumpto "Examples" "assertlist_export_ids##examples"}{...}
{viewerjumpto "Names used by the program" "assertlist_export_ids##names"}{...}
{title:Title}

{phang}
{bf:assertlist_export_ids} {hline 2} Creates a new tab within the {help assertlist} output spreadsheet, with 1 row for each dataset row that failed any assertion and a list of the 
assertions it failed. 

{marker syntax}{...}
{title:Syntax}
{p 8 16 2}
{opt assertlist_export_ids}{cmd:,}   {it:{help assertlist_export_ids##excel:EXCEL}}(string) [{it:{help assertlist_export_ids##format:FORMAT}} {it:{help assertlist_export_ids##listsheet:LISTSHEET}}]
{p_end}

{synoptline}
{p2colreset}{...}
{p 4 6 2}

{marker description}{...}
{title:Description}

{pstd} {cmd:assertlist_export_ids} is a companion for the {help assertlist} command. {cmd:assertlist} lists observations that contradict an 
	assert command and provides details around WHICH rows failed the assertion, and HOW. {p_end}

{pstd} {cmd: assertlist_export_ids} provides a high level overview of results by creating a new excel tab within the assertion output spreadsheet.  
	This tab has a single row for each dataset row that failed 1 or more assertions, with its row number, the ID variables provided in {bf:{help assertlist##idlist:IDLIST}}, and columns
showing which assertions it failed. {p_end}

{pstd} If the assertions used different {bf:IDLIST}s, the tab has a column for every ID variable. A cell is blank if that ID was not in the {bf:IDLIST} of any assertion the row failed. All
assertions in the file should come from one dataset in one row order, because rows are matched by row number. {p_end}

{pstd} {cmd:assertlist_export_ids} can only be used if the {help assertlist##excel:EXCEL} option was specified while running {cmd:assertlist}. 
	If the output file does not exist, the program will exit immediately.  {p_end}

{pstd} {cmd:assertlist_export_ids} may be run after {cmd:assertlist} or {cmd:assertlist_cleanup}. 
It may be run again on the same file; the tab is replaced. If no assertion failed, it shows a message and makes no tab. {p_end}

{pstd} Other sheets in the workbook, which {cmd:assertlist} did not make, are skipped. {p_end}

{pstd} The dataset in memory is not changed. {p_end}
	
	   
{pstd} {cmd:assertlist_export_ids} requires Stata 16 or later. {p_end}

{hline}

{title:Required Input} 

{marker excel}
{pstd} {bf: EXCEL} - Name of the workbook that holds the output of {help assertlist} or {help assertlist_cleanup}. {p_end}

{pstd} {bf:NOTE: The input for {it:EXCEL} can include just the file name (goes to current folder) or a folder} 
        {bf: path and file name. Do {it:NOT} include double quotes around the path and filename for output Excel file.}{p_end}

{title:Optional Input} 
{marker format}
{pstd} {bf:FORMAT} - {cmd:assertlist_export_ids} defaults to unformatted columns. 
When {cmd:format} is specified the file will be formatted with text, color and width options making the spreadsheet easy for the user to read.
Leave {cmd:format} out if the file is large: the program runs faster and avoids Excel formatting errors. {p_end}

{marker listsheet}
{pstd} {bf:LISTSHEET} - Adds the name of the sheet that lists the failed assertion, in square brackets, after the {help assertlist##tag:TAG} or the syntax of the assertion. 
For example, {it:1 : MPG seems very high} becomes {it:1 : MPG seems very high [mpg_fix]}. 
A reviewer who wants to correct a value then knows which sheet to open. This helps most if the workbook has many sheets. {p_end}

{title:Output}

{pmore} Program creates "{bf:List of IDs failed assertions}" tab in provided excel file. 
	The column names depend on if this program is run before or after {help assertlist_cleanup} {p_end}

{dlgtab:Column names BEFORE assertlist_cleanup}
{pmore2} 1. {bf:_al_idlist}:	--->	{it:List of variables used to identify line in {help assertlist} from the {help assertlist##idlist:IDLIST} option} {p_end}
{pmore2} 2. {bf:_al_obs_number}:	--->	{it:Row number in the dataset} {p_end}
{pmore2} 3. {bf:IDLIST variables}:	--->	{it:One column for each ID variable} {p_end}
{pmore2} 4. {bf:_al_number_assertions_failed}:	--->	{it:Total number of assertions line failed} {p_end}
{pmore2} 5. {bf:for each number of failed assertions in _al_number_assertions_failed:}{p_end}
{pmore3} a. {bf:_al_assertion_details#}:	--->	{it:Description of failed assertion} {p_end}

{pmore2} {bf:NOTE: `#' will be 1 up to `_al_number_assertions_failed' for that line}{p_end}

{dlgtab:Column names AFTER assertlist_cleanup}
{pmore2} 1. {bf:List of Variables Used to Identify Line in Assertion} {p_end}
{pmore2} 2. {bf:Observation Number in Dataset} {p_end}
{pmore2} 3. {bf:IDLIST variables} {p_end}
{pmore2} 4. {bf:Number of Assertions Line Failed} {p_end}
{pmore2} 5. {bf:for each number of failed assertions in _al_number_assertions_failed:}{p_end}
{pmore3} a. {bf:Assertion Tag or Syntax for # Failed Assertion} {p_end}

{pmore2} {bf:NOTE: `#' will be 1 up to `_al_number_assertions_failed' for that line}{p_end}

{hline}

{marker limitations}{...}
{title:Limitations}

{pstd} {bf:Workbooks that are open or read-only.} Close the workbook in Excel before you run {cmd:assertlist_export_ids}. Otherwise it 
stops with an error, such as {it:could not be saved}. {p_end}

{pstd} {bf:Quotation marks around file names.} If you put quotation marks around a name in {cmd:EXCEL}, the program stops and says that 
the spreadsheet does not exist, even if it does. {p_end}

{pstd} {bf:More than 110 failed assertions in one row.} In a file that has been through {help assertlist_cleanup}, some column names 
have the wrong ending, such as 111st. The results are not affected. {p_end}

{marker examples}{...}
{title:Examples}

{pstd} Check three things in Stata's auto dataset {p_end}
{phang2}{cmd:. sysuse auto, clear}{p_end}
{phang2}{cmd:. assertlist mpg < 40, excel(auto_ids) sheet(mpg) idlist(make) list(mpg) tag(MPG seems very high)}{p_end}
{phang2}{cmd:. assertlist trunk < 22, excel(auto_ids) sheet(trunk) idlist(make) list(trunk) tag(Trunk seems very large)}{p_end}
{phang2}{cmd:. assertlist rep78 < 5 if !missing(rep78), excel(auto_ids) sheet(rep78) idlist(make) list(rep78) tag(Repair record is the highest value)}{p_end}

{pstd} Add a tab with one row for each car that failed any of them. The VW Diesel failed two. {p_end}
{phang2}{cmd:. assertlist_export_ids, excel(auto_ids) format}{p_end}

{pstd} Make the tab again, with the name of the sheet after each tag {p_end}
{phang2}{cmd:. assertlist_export_ids, excel(auto_ids) format listsheet}{p_end}

{marker names}{...}
{title:Names used by the program}

{pstd} If you specify {help assertlist_export_ids##format:FORMAT}, {cmd:assertlist_export_ids} leaves these Mata objects behind when it ends: 
{cmd:al_b}, {cmd:bold_font}, {cmd:assertlist_header} and {cmd:format_width_#}. 
The object {cmd:al_b} holds the open Excel workbook and the others hold numbers for its fonts and formats. 
If you have Mata objects with these names, they are replaced. The # is a number, and there may be several. {cmd:mata clear} removes them, along with your own Mata objects. The 
program does not use any global macros. {p_end}

{hline}

{title:Authors}
{p}

Mary Kay Trimner & Dale Rhoda, Biostat Global Consulting

Email {browse "mailto:Dale.Rhoda@biostatglobal.com":Dale.Rhoda@biostatglobal.com}

{pstd} Biostat Global Consulting has also created three additional programs that go along with {cmd:assertlist_export_ids} : {p_end}
{pstd} {help assertlist} : Initial program that must be run prior to running {cmd:assertlist_export_ids}. {p_end}
{pmore} {cmd:Assertlist} - List observations that contradict an assert command. {p_end}
{pstd} {help assertlist_cleanup} - Cleans up excel file generated by assertlist. {p_end}
{pstd} {help assertlist_replace} - To be run after {cmd:assertlist}/{cmd:assertlist_cleanup}. {p_end}
{pmore} Pulls all populated corrected variable values from {cmd:assertlist}/{cmd:assertlist_cleanup} {it:fix} worksheets and puts them in a .do file as replace statements. {p_end}

{title:See Also}
{help assert}
{help assertlist}
{help assertlist_cleanup}
{help assertlist_replace}
