{smcl}
{* *! version 2.31 28Dec2026}{...}
{vieweralsosee "[D] assert" "mansection D assert"}{...}
{viewerjumpto "Syntax" "assertlist##syntax"}{...}
{viewerjumpto "Description" "assertlist##description"}{...}
{viewerjumpto "Limitations" "assertlist##limitations"}{...}
{viewerjumpto "Examples" "assertlist##examples"}{...}
{viewerjumpto "Names used by the program" "assertlist##names"}{...}
{title:Title}

{phang}
{bf:assertlist} {hline 2} List observations that contradict an assert command


{marker syntax}{...}
{title:Syntax}

{p 8 16 2}
{opt assertlist} {it:{help exp}} {ifin} [{cmd:,} 
          {it:{help assertlist##list:LIST}}(varlist) 
		  {it:{help assertlist##excel:EXCEL}}(string)
		  {it:{help assertlist##sheet:SHEET}}(string)
	      	  {it:{help assertlist##tag:TAG}}(string) 
		  {it:{help assertlist##fix:FIX}}
		  {it:{help assertlist##idlist:IDlist}}(varlist) 
		  {it:{help assertlist##checklist:CHECKlist}}(varlist)
		  {it:{help assertlist##format:FORMAT}}
		  {it:{help assertlist##simplify:SIMPLIFY}}
          {it:{help assertlist##reviewed:REVIEWED}}(string)
 ] {p_end}

{synoptline}
{p2colreset}{...}
{p 4 6 2}

{marker description}{...}

{title:Description}


{pstd} {cmd:assertlist} is a wrapper for the {cmd:assert} command.  By itself, 
       {cmd:assert} only lists HOW MANY dataset rows contradict the assertion.  
	   {cmd:assertlist} helps understand WHICH rows contradict the assertion, 
	   and HOW.
	   {p_end}  
	   
{pstd} This can be very useful when cleaning a dataset: find observations that
       do not meet one of your expectations and list variables with unexpected
	   values and those that uniquely identify the row so you can
	   correct the unexpected value, or change it to missing.
	   {p_end}	 
	   
{pstd} In the simplest case you may check an assertion without specifying any 
       options, and assertlist will show the row numbers of observations that 
	   contradict the assertion.  Sometimes row numbers alone are helpful.
	   {p_end}

{pstd} The command options a) specify variables whose contents should be 
       listed, b) add helpful tags to remind you what assertion was contradicted,
	   c) direct output to an Excel spreadsheet, and d) insert additional 
	   columns in the spreadsheet to facilitate fixing unexpected values.
	   {p_end}
	   
{pstd} {bf:A failed assertion does not stop your .do file.} {cmd:assert} ends with an error if any row contradicts the assertion. 
{cmd:assertlist} lists the rows, ends with return code 0, and your .do file continues. It stops with an error only if it cannot 
check the assertion or write the output. {p_end}

{pstd} See {help assertlist##examples:Examples} below. {p_end}

{pstd} {bf:Check the ID variables first.} If the variables that identify the rows may contain errors, check and correct them 
before you run other assertions: run the assertions about the ID variables, make those corrections, and then run the other assertions 
on the corrected dataset. {help assertlist_replace} finds each row by the ID values that were in the dataset when {cmd:assertlist} ran. 
If one .do file corrects an ID variable and then another variable in the same row, the second correction does not find its row, 
and Stata does not show an error. {p_end}

{pstd} {cmd:assertlist} requires Stata 16 or later. {p_end}

{hline}

{title:Required Input} 

{marker exp}
{pstd} {bf:exp} - Logical expression that resolves to either TRUE or FALSE for 
       each row of the dataset. All rows where the expression is FALSE will be 
	   displayed on the screen (default) or sent to an
	   {help assertlist##excel:EXCEL} spreadsheet. 
	   {p_end}

{marker missing}
{pmore} {bf:Missing values count as TRUE.} If {bf:exp} itself is missing for a row, that row passes, 
as it does with Stata's {help assert} command. This matters when {bf:exp} is a variable or a calculation. 
For example, {cmd:assertlist consent} passes every row where {it:consent} is 1 or missing 
and lists only the rows where it is 0. {p_end}

{pmore} To list rows with missing values, write a comparison or test for missing values directly: 
{cmd:assertlist consent == 1} lists rows where {it:consent} is 0 or missing, and 
{cmd:assertlist !missing(consent)} lists only rows where it is missing. {p_end}

{pmore} In a comparison, Stata treats a missing value as larger than any number, so 
{cmd:assertlist age < 5} lists rows where {it:age} is missing and {cmd:assertlist age > 5} does not. {p_end}

{pmore} If {bf:exp} is text, or a number other than 0, 1 or missing in any row it covers, {cmd:assertlist} stops 
with return code 99 and writes nothing. (Here it differs from {cmd:assert}, which treats every number except 0 as TRUE.) {p_end}

{marker practice}
{pmore} {bf:Good practice: assert a condition, and say what should happen to missing values.} {p_end}

{pmore2} 1. Assert a condition, not just a variable. Write {cmd:assertlist consent == 1}, not {cmd:assertlist consent}. 
The condition shows the reader what you expect, and it works however the variable is coded. {p_end}

{pmore2} 2. If a variable in the assertion can be missing, treat missing values explicitly. 
To list rows where {it:age} is missing, write {cmd:assertlist age > 5 & !missing(age)}. 
To leave those rows out of the check, write {cmd:assertlist age > 5 if !missing(age)}. {p_end}

{pmore2} 3. Do the same if the assertion uses a function, a calculation or other code that could give a missing value, 
even if the variables themselves are not missing. For example, {it:weight / height} is missing where {it:height} is 0, so 
{cmd:assertlist weight / height > 2} passes that row. To list it, write 
{cmd:assertlist weight / height > 2 & !missing(weight / height)}. {p_end}

{title:Optional Input} 
	   	   
{dlgtab:Customize Output} 
{marker list}
{pstd} {bf:LIST} - varlist whose contents are displayed in the output window, or written to 
       {help assertlist##excel:EXCEL} if you specify it, for rows where {bf:exp} is false {p_end}

{pmore} If the {bf:LIST} option is specified with the {help assertlist##fix:FIX} option,
		these variables are listed in addition to the variables in the 
		{help assertlist##idlist:IDlist} and {help assertlist##checklist:CHECKlist}
		options.
		{p_end}

{pmore} {bf:KEEP}(varlist) is accepted as another name for {bf:LIST}. {p_end}

{pmore} {bf:NOTE: If {help assertlist##list:LIST}, {help assertlist##idlist:IDLIST} and }
        {bf:{help assertlist##fix:FIX} are not }
        {bf:specified, assertlist simply displays the row numbers of all lines }
		{bf:that contradict the assertion.} {p_end}

{dlgtab:Send Output to Excel} 
{marker excel} 

{pstd} {bf: EXCEL} - Name of the {bf:Excel} workbook that will hold the output. 
       {p_end}

{pmore} This can include just the file name (goes to current folder) or a folder 
        path and file name. Do {it:NOT} include double quotes around the path 
		and filename for output excel file. {p_end}

{pmore} The program always writes an .xlsx file. If you specify a name that ends in .xls, the file is named .xlsx instead. {p_end}

{pmore} If the output file does not exist, a new file is created. If it does 
        exist, {cmd:assertlist} will attempt to add new output to the file.
		It is common to send output from numerous different assertions to
		the same output file.
		{p_end}

{pmore} {bf:If you run the same .do file again, the results are added to the file again.} To start over, erase the Excel file at the top of 
your .do file, such as {cmd:capture erase checks.xlsx}. Do not do this after someone has typed corrections in the file. {p_end}

{pmore} New output cannot be added to a file that has been through {help assertlist_cleanup}. Use a new file, or the 
        original file if you used the NAME option with {cmd:assertlist_cleanup}. {p_end}

{pmore} Dates are written as text, such as 06/Jan/2025. Times (%tc) are written as 15/Mar/2026 15:30:00. Months, quarters and 
        other dates that do not count days are written in the variable's own format. {p_end}

{pmore} If a variable has value labels, the numbers are written to Excel, not the labels. Output on the screen shows the labels. {p_end}

{pmore} When you specify {bf: EXCEL}, the command will always make an entry in the 
        worksheet named `{help assertlist##assertlist_summary:Assertlist_Summary}' (This is a summary sheet with a 
		hard-wired name.) 
		{p_end}
		
{pmore} If there are 0 exceptions to {cmd:exp}, the command will NOT generate a 
        worksheet to hold exceptions, but it will always make an entry in 
		the summary tab. 
		{p_end}
		
{pmore} If there are 1+ exceptions to {cmd:exp}, the command will make an 
        entry in the summary tab AND write the exceptions to the requested 
		{help assertlist##sheet:SHEET}.
		{p_end}

{marker assertlist_summary}
{pstd} {bf:Assertlist_Summary} - Summary sheet that contains the following information for each assertion: {p_end}

{pmore2} 1. {bf:_al_check_sequence}:	{it: Sequential counter for assertions whose output was directed to this {cmd:EXCEL} file.} {p_end}
{pmore2} 2. {bf:_al_assertion_syntax}: {it: Contains {cmd:exp} syntax.} {p_end}
{pmore2} 3. {bf:_al_tag}:		{it:String provided in {help assertlist##tag:TAG}, if any.} {p_end}
{pmore2} 4. {bf:_al_total}: 		{it: Total number of observations {cmd:exp} was evaluated on.  (Depends on [if] and [in].)} {p_end}
{pmore2} 5. {bf:_al_number_passed}:	{it: Number of observations for which {cmd:exp} was TRUE or missing.} {p_end}
{pmore2} 6. {bf:_al_number_failed}:	{it: Number of observations for which {cmd:exp} was FALSE.} {p_end}
{pmore2} 7. {bf:_al_note1}:		{it: Note regarding results.} {p_end}
{pmore2} 8. {bf:_al_sheet}:		{it: Name of excel {help assertlist##sheet:SHEET} with results from assertion, if any.} {p_end}
{pmore2} 9. {bf:_al_idlist}:		{it: Variables provided in {help assertlist##idlist:IDlist}, if any.} {p_end}
{pmore2} 10. {bf:_al_list}:		{it: Variables provided in {help assertlist##list:LIST}, if any.} {p_end}
{pmore2} 11. {bf:_al_checklist}:		{it: Variables provided in {help assertlist##checklist:CHECKlist}, if any.} {p_end}
{pmore2} 12. {bf:_al_number_reviewed}:	{it: Of the observations in _al_number_failed, the number that are not listed because they were reviewed earlier. }
{it:The sheet has this column only if you specify {help assertlist##reviewed:REVIEWED}.} {p_end}
{pmore} 

{marker sheet}
{pstd} {bf:SHEET} - Name of Excel worksheet {p_end}

{pmore} {bf:SHEET} is only an option when {help assertlist##excel:EXCEL} is specified.
		It must be a valid Excel sheet name and it CANNOT be 
		Assertlist_Summary, in upper or lower case. It cannot contain an apostrophe, a quotation mark or any of these characters: 
		{bf:: \ / ? * [ ]}. If {help assertlist##excel:EXCEL} option is specified and {bf:SHEET} is not provided, 
		the sheet will be the sequence number, such as {bf:3}, or {bf:3_fix} when the {help assertlist##fix:FIX} option is specified. 
		If the file already has a sheet with that name, the output is added to it.
		{p_end}

{pmore} If the {bf:sheet} already exists, the new output is appended to the existing sheet. Excel ignores upper and lower case in sheet names, so {it:Check} and {it:check} are the same
sheet.{p_end}

{pmore} Do {it:NOT} put double quotes around the name of the sheet. {p_end}

{pmore} Excel allows 31 characters. A longer name is cut to 31 characters, or to 27 plus {it:_fix} if you specify {help assertlist##fix:FIX}. 
Two long names that begin with the same characters can therefore become the same sheet. With {help assertlist##fix:FIX}, two underscores 
in a row are changed to one. {p_end}

{pmore} {bf:Note: Do not include the string {it:"_fix"} at the end of any SHEET names as the program uses this to run certain steps.} {p_end}

{pmore}
{bf:Note: A SHEET can only have 1 set of {help assertlist##idlist:IDlist} variables. }
	{bf:If the {help assertlist##fix:FIX} option is specified, it can also only have 1 set of {help assertlist##list:LIST} variables.}
	{bf:If the user would like to complete an assertion with a different combination of {help assertlist##idlist:IDlist} and {help assertlist##list:LIST} variables}
	{bf:they will need to create a new SHEET.} {p_end}

{pmore} If the {help assertlist##fix:FIX} option is not specified, 
        {bf:SHEET} will be populated with the following: {p_end}
{pmore2} 1. {bf:_al_check_sequence}:	{it: Sequential counter for assertions whose output was directed to this {cmd:EXCEL} file.} {p_end}
{pmore2} 2. {bf:_al_obs_number}:	{it: Row number in the dataset.} {p_end}
{pmore2} 3. {bf:IDlist variables}: 	{it:One column for each of the variables in {help assertlist##idlist:IDlist}}. {p_end}
{pmore2} 4. {bf:_al_assertion_syntax}: {it: Contains {cmd:exp} syntax.} {p_end}
{pmore2} 5. {bf:_al_tag}:		{it:String provided in {help assertlist##tag:TAG}, if any.} {p_end}
{pmore2} 6. {bf:var list}: 		{it:Variables provided in {help assertlist##list:LIST} option for all assertions on specified {help assertlist##sheet:SHEET}}. {p_end}

{pmore} {bf:Note: If {help assertlist##idlist:IDLIST} is not provided, only the row number identifies each row.} {p_end}

{marker tag}
{pstd} {bf:TAG} - user-specified string to list with the output (Often a short 
       description of what you tested and why.)
	   {p_end}

{pmore} {bf:TAG} is optional, but we encourage you to include one with every assertion. A person who reviews the output can understand {it:Child is older than 59 months} more 
easily than {cmd:age_months <= 59 | missing(age_months)}. If you leave {bf:TAG} out, the reviewer sees only the syntax of the assertion, also on the sheet that
{help assertlist_export_ids} makes. {p_end}

{pmore} {bf:NOTE: Do {it:NOT} put double quotes around tag text.} {p_end}

{marker fix}
{pstd} {bf: FIX} - Generates a worksheet with additional columns to 
       help data managers correct (or 'fix') errant data values. {p_end}

{pmore} {bf: Note: The program works best when FIX output goes to a different }
		{bf: sheet than non-fix output. So when the user specifies the FIX option, }
		{bf: assertlist will }
        {bf: send output to a worksheet with the name }
		{bf: specified in the SHEET option PLUS the characters _fix.} 
		{p_end}

{pmore} When the user specifies the FIX option, the program will add these columns to the output: {p_end}
{pmore2} 1. {bf:_al_check_sequence}:	{it: Sequential counter for assertions whose output was directed to this {cmd:EXCEL} file.} {p_end}
{pmore2} 2. {bf:_al_num_var_checked}:	{it:Number of variables in the {help assertlist##checklist:CHECKlist}.} {p_end}
{pmore2} 3. {bf:_al_obs_number}:	{it: Row number in the dataset.} {p_end}
{pmore2} 4. {bf:IDlist variables}: 	{it:One column for each of the variables in {help assertlist##idlist:IDlist}}. {p_end}
{pmore2} 5. {bf:_al_assertion_syntax}: {it: Contains {cmd:exp} syntax.} {p_end}
{pmore2} 6. {bf:_al_tag}:		{it:String provided in {help assertlist##tag:TAG}, if any.} {p_end}
{pmore2} 7. {bf:LIST variables}:	{it: One column for each of the variables in {help assertlist##list:LIST}}.{p_end}
{pmore2} 8. {bf:_al_review_OK_or_UNABLE}: {it:Empty cell where a reviewer can record what they found if no correction is needed.} {p_end}
{pmore2} 9. {bf:for each variable in {help assertlist##checklist:CHECKlist}:} {p_end}
{pmore3} a. {bf:_al_var_#}:		{it:Variable name} {p_end}
{pmore3} b. {bf:_al_var_type_#}:	{it:Variable type} {p_end}
{pmore3} c. {bf:_al_original_var_#}:	{it:Original variable value} {p_end}
{pmore3} d. {bf:_al_correct_var_#}:	{it:Blank cell, yellow if you specify {help assertlist##format:FORMAT}.  May be }
            {it: populated later by the data manager, with a correct value that }
			{it: should update the dataset's current errant value.} {p_end}

{pmore} You can add your own columns to the right of these columns. If one of them is named {bf:Note} or {bf:Notes}, in upper or lower case, {help assertlist_replace}
puts the notes in the .do file as comments. {help assertlist_cleanup} adds a column named {bf:Note} if there is none. {p_end}

{marker review}{...}
{pmore} {bf:Recording the result of a review.} Each row of the sheet is one observation that failed one assertion, and has one cell in {bf:_al_review_OK_or_UNABLE}.
Leave it empty if you type a correction. If no correction is needed, type one of these, in upper or lower case: {p_end}
{pmore2} {bf:OK} - The values were confirmed against the source record. {p_end}
{pmore2} {bf:UNABLE} - The source record could not be checked. {p_end}
{pmore} An empty cell and no correction means that the row has not been reviewed. {help assertlist_replace##review:assertlist_replace} counts the entries and lists them as
comments in the .do file. The next time you check the data, {cmd:assertlist} lists these rows again, unless you specify {help assertlist##reviewed:REVIEWED}. {p_end}

{pmore} The program cannot make a dropdown list of the two entries. If you add one in Excel (Data Validation), it stays when {cmd:assertlist} adds more output to the sheet. {p_end}

{pmore} {bf:The columns for CHECKlist variables are one column farther to the right than before version 2.29.} If a .do file of yours types corrections with {help putexcel},
change the names of the cells, such as J2 to K2. If more output is added to a sheet that was made by an earlier version, the sheet keeps its columns and gets no
column for the result of a review. {p_end}

{pmore} {bf:Note: If the data manager fills in a correct value and the {cmd:assertlist_replace} program is run, the replace syntax is placed into a .do file for data cleaning purposes.} (See
{help assertlist_replace}.) {p_end}
{marker idlist}
{pstd} {bf:IDlist} - List of variables that uniquely identify each observation. 
        These variables will be included in the replace syntax for corrections. 
		{p_end}

{pmore} {bf:IDlist} can be populated for any assertions. The row number, {bf:_al_obs_number}, is always written too, and is the only identifier if {bf:IDLIST} is not specified.{p_end}

{pmore} {bf:IDlist cannot include a variable with a date or time format}, such as %td or %tc. {cmd:assertlist} stops with 
return code 99 and writes nothing. Dates are written to Excel as text, so {help assertlist_replace} could not use them to find the row. 
If you need a date to identify rows, make a copy without the format and use the copy: {cmd:gen double id_dob = dob}. 
Dates are allowed in {bf:LIST} and {bf:CHECKlist}. {p_end}

{pmore} {cmd:assertlist} shows a warning if the variables in {bf:IDlist} do not uniquely identify each row, and then continues. {p_end}

{pmore} {bf:Note: It is best practice to use the same set of IDs across all assertions within the same excel file.}
	{bf: Be sure that ID variable or variables uniquely identify each row. If you do not have a unique ID, you can create one prior to running this program. } {p_end}

{marker checklist}
{pstd} {bf:CHECKlist} - List of variables used in {cmd:exp} that you may wish to correct later.  
        Every variable listed here will receive extra columns in the spreadsheet to facilitate corrections.{p_end}

{pmore} {bf:CHECKlist} must be provided if {help assertlist##excel:EXCEL} 
        and {help assertlist##fix:FIX} options are specified. {p_end}
{pmore} {bf:CHECKlist} should only be provided if 
        {help assertlist##excel:EXCEL} and 
		{help assertlist##fix:FIX} options are specified; it will 
		otherwise be ignored. {p_end}

{pmore} {bf: NOTE: CHECKlist should be all inclusive. If checking a date with }
        {bf:separate variables for month, day and year components, all three }
		{bf:components need to be provided if they might be corrected later. }
		{bf:It is sometimes convenient to hold a long list of variable names in a }
		{bf:local macro and list the macro in the IDlist or CHECKlist options.}
		{p_end}

{marker format}
{pstd} {bf:FORMAT} - {cmd:assertlist} defaults to unformatted columns. 
When {cmd:format} is specified the file will be formatted with text, color and width options making the spreadsheet easy for the user to read.  
Leave {cmd:format} out if the file is large: the program runs faster and avoids Excel formatting errors. {p_end}

{pmore} With {cmd:format} and {help assertlist##fix:FIX}, the yellow cells for string variables have Excel's text format, so a value such as 0005 keeps its zeros.
The cells for the result of a review are light blue. {p_end}

{pmore2} {bf:NOTE: If a SHEET is formatted during a prior {help assertlist} run this formatting will not be undone.}
{bf:If a later run sends output to an unformatted SHEET and specifies {it:format}, assertlist will {it:ADD} formatting to that sheet.} {p_end}

{marker simplify}
{pstd} {bf:SIMPLIFY} - Hides four columns of the {bf:Assertlist_Summary} sheet, so it is easier to read: 
_al_note1, _al_idlist, _al_list and _al_checklist. {p_end}

{pmore} {bf:SIMPLIFY} has an effect only when {help assertlist##format:FORMAT} is also specified. 
The columns are hidden, not deleted. To see them, unhide the columns in Excel. {p_end}

{dlgtab:Leave Out Rows That Were Reviewed Earlier}
{marker reviewed}
{pstd} {bf:REVIEWED} - Names of one or more workbooks that {cmd:assertlist} made earlier with {help assertlist##fix:FIX}. An observation that was marked OK or UNABLE
there is not listed again if nothing has changed. This helps if you receive a dataset more than once, with some new or corrected rows each time. {p_end}

{pmore} {bf:An observation is left out if} a {it:_fix} sheet in one of the workbooks has a row where all of these are true: {p_end}
{pmore2} 1. The {help assertlist##review:result of the review} is OK or UNABLE, and no corrected value was typed. {p_end}
{pmore2} 2. The assertion is the same text, including {cmd:if} and {cmd:in}. {p_end}
{pmore2} 3. The {help assertlist##idlist:IDlist} has the same variables, and they have the same values. {p_end}
{pmore2} 4. The {help assertlist##checklist:CHECKlist} variables on that row have the same values as now. So do the {help assertlist##list:LIST} variables that are in the assertion. {p_end}

{pmore} If anything is different, the observation is listed again. The number of the row, the {cmd:TAG} and the name of the sheet do not matter. {p_end}

{pmore} The program shows how many observations it left out, and writes the number on the {help assertlist##assertlist_summary:Assertlist_Summary} sheet, in
{bf:_al_number_reviewed}. These observations still contradict the assertion, so they are also counted in {bf:_al_number_failed}: passed plus failed equals the total, and failed
minus reviewed is the number that are listed. If every observation that failed was reviewed earlier, no sheet is made for them. {p_end}

{pmore} {bf:Name every workbook that has reviews.} Observations that are left out of the new workbook are not in it. If you name only that workbook the next time, they are
listed again. Put a space between the names, and quotation marks around a name that has spaces: {cmd:reviewed("round 1" round2)}. The order does not matter. {p_end}

{pmore} {bf:Put every variable of the assertion in CHECKlist or LIST.} The workbook has the values of those variables only. If another variable in the assertion changes, the program
cannot notice it. {p_end}

{pmore} {bf:How values are compared.} Text must be exactly the same, and so must whole numbers. In numbers with decimals, a difference that comes only from the way the number is stored
does not count, such as 0.1 stored as float in one dataset and as double in the next. An empty cell matches any missing value. {p_end}

{pmore} {cmd:REVIEWED} needs {help assertlist##idlist:IDlist}. Observations that have the same {cmd:IDlist} values as another observation in the dataset are always listed. {p_end}

{pmore} The workbooks may have been through {help assertlist_cleanup}. They are not changed. {cmd:REVIEWED} works with or without {cmd:FIX} and {cmd:EXCEL}. {p_end}

{hline}

{pstd} {cmd:assertlist} stops with an error in these cases: {p_end}
{pmore2} 1. Variables provided in the {help assertlist##list:LIST}, 
            {help assertlist##idlist:IDlist} or 
			{help assertlist##checklist:CHECKlist} options do not exist 
			in current dataset or the varnames are variables generated by 
			the {cmd:assertlist} program. The dataset cannot contain a variable named _al_obs_number, 
			_al_check_sequence, _al_assertion_syntax, _al_tag or _al_asrt.{p_end}
{pmore2} 2. {help assertlist##exp:exp} is nonsensical and cannot be 
            evaluated or does not resolve to only TRUE, FALSE or missing. {p_end}
{pmore2} 3. {help assertlist##fix:FIX} option specified but 
            {help assertlist##excel:EXCEL} and/or 
			{help assertlist##checklist:CHECKlist} are not provided. {p_end}
{pmore2} 4. {help assertlist##excel:EXCEL} is a file that has been through {help assertlist_cleanup}. {p_end}
{pmore2} 5. User specifies a {help assertlist##sheet:SHEET} named 
            "Assertlist_Summary", or a name that has a character that is not allowed. {p_end}
{pmore2} 6. {help assertlist##sheet:SHEET} ends in _fix and {help assertlist##fix:FIX} is not specified. {p_end}
{pmore2} 7. {help assertlist##idlist:IDlist} includes a variable with a date or time format. {p_end}
{pmore2} 8. {help assertlist##sheet:SHEET} already exists and has a different {help assertlist##idlist:IDlist}, or, 
            with {help assertlist##fix:FIX}, a different {help assertlist##list:LIST}. {p_end}
{pmore2} 9. You added columns to a {help assertlist##fix:FIX} sheet, and the new {help assertlist##checklist:CHECKlist} would need their space. {p_end}
{pmore2} 10. A workbook in {help assertlist##reviewed:REVIEWED} does not exist, or {help assertlist##idlist:IDlist} is not specified with {cmd:REVIEWED}. {p_end}
{pmore2} 11. {help assertlist##exp:exp} or {cmd:if} uses {help assertlist##limitations:returned results}: {cmd:r()}, {cmd:e()} or {cmd:s()}. {p_end}

{marker limitations}{...}
{title:Limitations}

{pstd} {bf:Assertions are about variables, not returned results.} {cmd:assertlist} checks assertions about the variables in the dataset. 
It stops with return code 99 if {it:exp} or {cmd:if} uses results returned by another command: {cmd:r()}, such as {cmd:r(mean)}, {cmd:e()}, such as 
{cmd:e(sample)}, or {cmd:s()}. {cmd:assertlist} runs other commands before it evaluates the assertion, so those results may have changed or may be gone. {p_end}

{pstd} If a limit comes from a returned result, save it first and use the saved value: {p_end}
{phang2}{cmd:. summarize price}{p_end}
{phang2}{cmd:. local top = r(mean) + 2*r(sd)}{p_end}
{phang2}{cmd:. assertlist price < `top', idlist(make) list(price)}{p_end}

{pstd} For an estimation sample, make a variable: {p_end}
{phang2}{cmd:. generate byte insample = e(sample)}{p_end}
{phang2}{cmd:. assertlist price < 9000 if insample == 1, idlist(make) list(price)} {p_end}

{pstd} {bf:Text that begins with an apostrophe.} An assertion cannot include text such as {cmd:"'Ain Defla"}, with an apostrophe right 
after the quotation mark. Write {cmd:char(39) + "Ain Defla"} instead. Such text is also a problem in an ID variable or as a corrected 
value. See {help assertlist_replace##limitations:assertlist_replace}. {p_end}

{pstd} {bf:Sheet names in other alphabets.} The limits of 31 characters, and 27 with {cmd:FIX}, are counted in bytes. A letter with an 
accent, or a Cyrillic or Arabic letter, uses 2 bytes, and a Chinese character uses 3. A longer name is cut, and if the cut falls inside 
a character, {cmd:assertlist} may stop with an error after the summary sheet lists the results. Use short sheet names: with {cmd:FIX}, 
at most 13 Cyrillic or Arabic letters or 9 Chinese characters. {p_end}

{pstd} {bf:Different IDLISTs in one workbook.} {help assertlist_replace} does not find conflicts between sheets that have different 
IDLISTs. Use the same {cmd:IDLIST} for every assertion that has {cmd:FIX}. {p_end}

{pstd} {bf:Names of ID variables.} If you will use {help assertlist_replace}, do not use an ID variable named status, idlist, tif, 
num_vars, no_id, no_var, have_corrected_value or make_corrections. {p_end}

{pstd} {bf:The name of an ID variable also cannot contain {cmd:_al_},} at the beginning or anywhere else, as in {it:child_al_no}. 
{help assertlist_replace} leaves such a variable out of the replace statements, so a correction can also change other rows, and there 
is no message. Rename the variable before you run {cmd:assertlist}. {p_end}

{pstd} {bf:Quotation marks in TAG} are left out of the output. {p_end}

{pstd} {bf:Long assertions and tags.} The summary sheet holds only the first 2,045 characters of an assertion or a {cmd:TAG}, and there is 
no message. The sheet that lists the rows has all of it. {p_end}

{pstd} {bf:Empty sheets.} If {cmd:SHEET} is the name of an empty sheet that is already in the workbook, {cmd:assertlist} stops with 
return code 102. {p_end}

{pstd} {bf:Size.} An Excel sheet has 1,048,576 rows. If more observations than that contradict the assertion, {cmd:assertlist} stops 
with an error, although the summary sheet says that the results are on a sheet. {p_end}

{pstd} {bf:Workbooks that are open or read-only.} Close the workbook in Excel before you run {cmd:assertlist}. Otherwise it stops with 
an error, such as {it:could not be saved}. {p_end}

{pstd} {bf:Quotation marks around file names.} If you put quotation marks around a name in {cmd:EXCEL}, the program stops with an error 
that does not name the cause, such as {it:type mismatch}. {p_end}

{marker examples}{...}
{title:Examples}

{pstd} These examples use Stata's auto dataset. The Excel files go to the current folder. For a longer demonstration, see the file {cmd:assertlist_demo.do}, which comes with the 
programs. {p_end}

{pstd} {bf:1. List rows on the screen} {p_end}
{phang2}{cmd:. sysuse auto, clear}{p_end}
{phang2}{cmd:. assertlist price < 15900}{p_end}
{phang2}{cmd:. assertlist price < 15900, idlist(make) list(price)}{p_end}
{phang2}{cmd:. assertlist headroom <= 3 if length <= 180, idlist(make) list(headroom length)}{p_end}

{pstd} {bf:2. Say what to do with missing values.} The variable {it:rep78} is missing for five cars. The first command lists them and the second leaves them out. {p_end}
{phang2}{cmd:. assertlist rep78 > 2 & !missing(rep78), idlist(make) list(rep78)}{p_end}
{phang2}{cmd:. assertlist rep78 > 2 if !missing(rep78), idlist(make) list(rep78)}{p_end}

{pstd} {bf:3. Send the results of several assertions to one Excel sheet} {p_end}
{phang2}{cmd:. assertlist price < 15900, excel(auto_checks) sheet(high values) idlist(make) list(price) tag(Price seems very high)}{p_end}
{phang2}{cmd:. assertlist mpg < 40, excel(auto_checks) sheet(high values) idlist(make) list(mpg) tag(MPG seems very high)}{p_end}

{pstd} {bf:4. Make a sheet for corrections.} Either variable might be wrong, so both are in {cmd:checklist}. The sheet will be named {it:sizes_fix}. {p_end}
{phang2}{cmd:. assertlist headroom <= 3 if length <= 180, excel(auto_checks) sheet(sizes) fix format idlist(make) checklist(headroom length)}{p_end}

{pstd} {bf:5. Make a copy of the workbook that is easier to read} {p_end}
{phang2}{cmd:. assertlist_cleanup, excel(auto_checks) name(auto_checks_clean) format idsort}{p_end}

{pstd} After someone types the correct values in the yellow cells, {help assertlist_replace##examples:assertlist_replace} turns them into a .do file. {p_end}

{pstd} {bf:6. Leave out rows that were reviewed earlier.} Mark the first car on the sheet {it:sizes_fix} as OK. The commands do what a reviewer does in Excel. Then check the data
again, and send the output to a new workbook. The car is not listed. {p_end}
{phang2}{cmd:. putexcel set auto_checks.xlsx, modify sheet(sizes_fix)}{p_end}
{phang2}{cmd:. putexcel G2 = "OK"}{p_end}
{phang2}{cmd:. putexcel close}{p_end}
{phang2}{cmd:. assertlist headroom <= 3 if length <= 180, excel(auto_checks_2) sheet(sizes) fix format idlist(make) checklist(headroom length) reviewed(auto_checks)}{p_end}

{marker names}{...}
{title:Names used by the program}

{pstd} {cmd:assertlist} uses the names below and leaves them behind when it ends. If you use the same names for something else, {cmd:assertlist} replaces your values. {p_end}

{pmore} {bf:Global macro:} {cmd:AL_SEQ} holds the sequence number of the most recent assertion. {p_end}

{pmore} {bf:Mata objects,} only if you specify {help assertlist##format:FORMAT}: {cmd:al_b}, {cmd:bold_font}, {cmd:assertlist_header}, {cmd:format_width_#}, {cmd:format_hide_#}, 
{cmd:format_highlight}, {cmd:format_highlight_text} and {cmd:format_review}. 
The object {cmd:al_b} holds the open Excel workbook and the others hold numbers for its fonts and formats. 
The # is a number, and there may be several. {cmd:mata clear} removes them, along with your own Mata objects. {p_end}

{pmore} {bf:Variables:} the names of the variables that {cmd:assertlist} creates begin with {cmd:_al_}. They are not added to your dataset. {p_end}

{title:Authors}
{p}

Mary Kay Trimner & Dale Rhoda, Biostat Global Consulting

Email {browse "mailto:Dale.Rhoda@biostatglobal.com":Dale.Rhoda@biostatglobal.com}

{pstd} Biostat Global Consulting created three additional companion programs to be run after {cmd:assertlist}: {p_end}
{pstd} {help assertlist_cleanup} - Cleans up excel file generated by assertlist. {p_end}
{pstd} {help assertlist_export_ids} - Provides a high level overview of results by creating a new excel tab within the assertion spreadsheet. 
				  This tab has a single row for each dataset row that failed 1 or more assertions with columns showing which assertions they failed. {p_end}
{pmore3}{bf: NOTE:To be run after {cmd:assertlist}/{cmd:assertlist_cleanup}}. {p_end}
{pstd} {help assertlist_replace} - Pulls all populated corrected variable values from fix worksheets within an assertlist spreadsheet and puts them in a .do file as replace statements.
{p_end}
{pmore3}{bf: NOTE:To be run after {cmd:assertlist}/{cmd:assertlist_cleanup}}. {p_end}

{title:See Also}
{help assert}
{help assertlist_cleanup}
{help assertlist_export_ids}
{help assertlist_replace}




