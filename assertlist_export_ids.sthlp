{smcl}
{* *! version 1.0 06Oct2017}{...}
{vieweralsosee "[D] assert" "mansection D assert"}{...}
{viewerjumpto "Syntax" "assertlist_export_ids##syntax"}{...}
{viewerjumpto "Description" "assertlist_export_ids##description"}{...}
{viewerjumpto "Remarks" "assertlist_cleanup##remarks"}{...}
{title:Title}

{phang}
{bf:assertlist_export_ids} {hline 2} Creates new tab within the {help assertlist} output spreadsheet which has 1 row per unique ID(s) and all the assertions that line failed. 

{marker syntax}{...}
{title:Syntax}
{p 8 16 2}
{opt assertlist_export_ids}{cmd:,}   {it:{help assertlist_export_ids##excel:EXCEL}}(string) [{it:{help assertlist_export_ids##format:FORMAT}}]
{p_end}

{synoptline}
{p2colreset}{...}
{p 4 6 2}

{marker description}{...}
{title:Description}

{pstd} {cmd:assertlist_export_ids} is a companion for the {help assertlist} command. {cmd:assertlist} lists observations that contradict an 
	assert command and provide details around WHICH rows failed the assertion, and HOW. {p_end}

{pstd} {cmd: assertlist_export_ids} provides a high level overview of results by creating a new excel tab within the assertion output spreadsheet.  
	This tab has a single row for each dataset row that failed 1 or more assertions, with its row number, the ID variables provided in {bf:{help assertlist##idlist:IDLIST}}, and columns
showing which assertions it failed. {p_end}

{pstd} If the assertions used different {bf:IDLIST}s, the tab has a column for every ID variable. A cell is blank if that ID was not in the {bf:IDLIST} of any assertion the row failed. All
assertions in the file should come from one dataset in one row order, because rows are matched by row number. {p_end}

{pstd} {cmd:assertlist_export_ids} can only be used if the {help assertlist##excel:EXCEL} option was specified while running {cmd:assertlist}. 
	If the output file does not exist, the program will exit immediately.  {p_end}

{pstd} {cmd:assertlist_export_ids} may be run after {cmd:assertlist} or {cmd:assertlist_cleanup}. 
It may be run again on the same file; the tab is replaced. If no assertion failed, it shows a message and makes no tab. {p_end}

{pstd} The dataset in memory is not changed. {p_end}
	
	   
{pstd} {cmd:assertlist_export_ids} requires Stata 16 or later. {p_end}

{hline}

{title:Required Input} 

{marker excel}
{pstd} {bf: EXCEL} - Name of the {help assertlist##excel:EXCEL} or {help assertlist_cleanup##excel:EXCEL} workbook that holds the {cmd:assertlist} output. {p_end}

{pstd} {bf:NOTE: The input for {it:EXCEL} can include just the file name (goes to current folder) or a folder} 
        {bf: path and file name. Do {it:NOT} include double quotes around the path and filename for output Excel file.}{p_end}

{title:Optional Input} 
{marker format}
{pstd} {bf:FORMAT} - {cmd:assertlist_export_ids} defaults to unformatted columns. 
When {cmd:format} is specified the file will be formatted with text, color and width options making the spreadsheet easy for the user to read.
This enables the user to run Stata faster and avoid potential Excel formatting errors due to large spreadsheets. 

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

{title:Authors}
{p}

Mary Kay Trimner & Dale Rhoda, Biostat Global Consulting

Email {browse "mailto:Dale.Rhoda@biostatglobal.com":Dale.Rhoda@biostatglobal.com}

Biostat Global Consulting has also created three additional programs that go along with {cmd:assertlist_export_ids} : 
{pstd} {help assertlist} : Initial program that must be run prior to running {cmd:assertlist_cleanup}. {p_end}
{pmore} {cmd:Assertlist}  List observations that contradict an assert command. {p_end}
{pstd} {help assertlist_cleanup} - Cleans up excel file generated by assertlist. {p_end}
{pstd} {help assertlist_replace} - To be run after {cmd:assertlist}/{cmd:assertlist_cleanup}. {p_end}
{pmore} Pulls all populated corrected variable values from {cmd:assertlist}/{cmd:assertlist_cleanup} {it:fix} worksheets and puts them in a .do file as replace statements. {p_end}

{title:See Also}
{help assert}
{help assertlist}
{help assertlist_cleanup}
{help assertlist_replace}
