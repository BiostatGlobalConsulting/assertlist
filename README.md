# assertlist

Stata commands for checking a dataset and correcting it with help from people who may or may not use Stata.

Often two teams clean a survey dataset together. The **data management team** manages the data in Stata and finds values that look wrong. The **records team** holds the source records that can settle the question, such as paper forms or photographs, and may not use Stata. With `assertlist`, an Excel workbook carries the questions one way and the answers back:

- The data management team writes assertions: statements that should be true for every observation, such as `inrange(age, 20, 74)`. `assertlist` lists the observations that contradict them in a workbook.
- A **reviewer** on the records team looks up each record. The reviewer types the correct value in the workbook, or records that the value was right or that the record could not be checked.
- `assertlist_replace` turns the reviewer's entries into a do-file of `replace` statements, so nobody has to retype a correction. Comments in the do-file say why each change was made.

[![An Excel sheet named checks_fix. Four rows list values that contradict an assertion. Yellow cells hold two corrections, 41 and 76.77. Light blue cells hold the entries OK and UNABLE. A column named Note holds two notes.](docs/checks_fix_sheet.png)](docs/checks_fix_sheet.png)

*A workbook after the review. The data are Stata's `nhanes2` dataset, with typing errors added for this example. The sheet `checks_fix` lists four values that contradict an assertion, after `assertlist_cleanup` with the `format` option. The reviewer typed corrections in two yellow cells (41 and 76.77), typed OK and UNABLE in two light blue cells, and wrote two notes. Click the picture to see it at full size.*

## The commands

| Command | Version | What it does |
|---|---|---|
| [`assertlist`](#assertlist-1) | 2.31 | Lists the observations that contradict an assertion, on the screen or in an Excel workbook |
| [`assertlist_cleanup`](#assertlist_cleanup) | 1.26 | Makes the workbook easier to read, and adds a column for notes |
| [`assertlist_export_ids`](#assertlist_export_ids) | 1.13 | Adds a sheet with one row for each observation that failed any assertion |
| [`assertlist_replace`](#assertlist_replace) | 1.14 | Turns the entries in the workbook into a do-file |

They require Stata 16 or later. Type `which assertlist` in Stata to see which version you have.

## Workflow

1. **Write assertions.** The data management team writes down what should be true of the data, such as valid values, skip patterns, and dates in order, and gives each statement to `assertlist`.
2. **Make the workbook.** Run the do-file. With the options `excel()` and `fix`, `assertlist` writes a workbook with cells for the reviewer. `assertlist_cleanup` and `assertlist_export_ids` make it easier to use.
3. **Send the workbook to the records team.** For each row, the reviewer checks the source record. Then the reviewer types the correct value, or OK if the record agrees with the dataset, or UNABLE if the record could not be checked.
4. **Turn the entries into a do-file.** When the workbook comes back, run `assertlist_replace`.
5. **Read the do-file, and then run it.** It makes the corrections in a new copy of the dataset.
6. **Check again, and repeat as needed.** With the option `reviewed()`, values that were marked OK or UNABLE are not listed again unless something has changed.

Check the variables that identify the observations first, and correct them before you check anything else. `assertlist_replace` uses them to find each row.

## How to use each command

The examples below use Stata's `auto` dataset and follow one another. Copy them into a do-file and run them in order, in a folder where Stata can save files. The help file of each command describes all of its options.

### assertlist

Checks an assertion and lists the observations that contradict it. The assertion has the same syntax as in Stata's `assert`, but a failed assertion does not stop the do-file.

**When to use it:** whenever you want to know which observations contradict a statement, and not only that some do.

Main options:

- `idlist()` names the variables that identify an observation, and `list()` names other variables to show.
- `tag()` is a short description of the check. It is optional, but a reviewer will understand a tag more easily than Stata syntax.
- `excel()` and `sheet()` send the results to a workbook. A summary sheet has a row for every assertion, also for those that no observation contradicts. If the workbook exists, the results are added to it.
- `fix` adds cells for a reviewer, on a sheet whose name ends in `_fix`. `checklist()` names the variables that may need a correction. Each one has an empty cell for the correct value. Each row also has a cell, in a column named `_al_review_OK_or_UNABLE`, for the result if no correction is needed.
- `format` adds colors and column widths.
- `reviewed()` names workbooks from earlier rounds. An observation that was marked OK or UNABLE there is not listed again if the assertion, the IDs, and the values are the same.

```stata
* Add a typing error to the dataset: the correct value is 22
sysuse auto, clear
replace mpg = 220 if make == "AMC Concord"
save auto_with_error, replace

* List the cars on the screen
assertlist mpg < 40, idlist(make) list(mpg weight)

* Send them to a workbook, with cells for a reviewer
capture erase auto_checks.xlsx
assertlist mpg < 40, excel(auto_checks) sheet(mpg) fix ///
    idlist(make) checklist(mpg) tag(Mileage should be under 40)
assertlist mpg < 30 if weight > 2500, excel(auto_checks) sheet(weight) fix ///
    idlist(make) checklist(mpg weight) tag(Heavier cars should have lower mileage)
```

The first `assertlist` command shows this. The column on the left is the row number:

```text
  +---------------------------------------+
  | _al_ob~r   make          mpg   weight |
  |---------------------------------------|
  |        1   AMC Concord   220    2,930 |
  |       71   VW Diesel      41    2,040 |
  +---------------------------------------+
```

### assertlist_cleanup

Gives the columns of the workbook titles that are easy to read. On each `_fix` sheet it also adds an empty column named `Note` on the right, where the reviewer can type anything about the row.

**When to use it:** after the last assertion, before the workbook goes to the records team. It is optional. `assertlist` cannot add more results to a workbook that has been through `assertlist_cleanup`, so it is a good idea to keep the original.

Main options:

- `name()` saves the result as a new workbook and keeps the original.
- `idsort` sorts each sheet by the ID variables, so the rows about one observation are together.
- `format` adds colors and column widths, as it does in `assertlist`.

```stata
assertlist_cleanup, excel(auto_checks) name(auto_review) format
```

### assertlist_export_ids

Adds a sheet named `List of IDs failed assertions`. It has one row for each observation that contradicted at least one assertion, and says which ones.

**When to use it:** when the reviewer has to find a paper form or open a file for each observation, and wants to do that only once.

Main options:

- `listsheet` puts the name of the sheet after each tag, so the reviewer knows where to type a correction.
- `format` adds formatting. Leave it out for a large workbook, because it is slower.

```stata
assertlist_export_ids, excel(auto_review) format listsheet
```

The new sheet has two rows. These are its last four columns:

| make | Number of Assertions Line Failed | Assertion Tag or Syntax for 1st Failed Assertion | Assertion Tag or Syntax for 2nd Failed Assertion |
|---|---|---|---|
| AMC Concord | 2 | 1 : Mileage should be under 40 [mpg_fix] | 2 : Heavier cars should have lower mileage [weight_fix] |
| VW Diesel | 1 | 1 : Mileage should be under 40 [mpg_fix] | |

### assertlist_replace

Reads the entries on every `_fix` sheet and writes a do-file. The do-file has a `replace` statement for each correction, with the assertion, the tag, and the reviewer's note in comments above it. Rows marked OK or UNABLE are listed in comments. `assertlist_replace` does not change your data; the do-file does, when you run it.

**When to use it:** when the workbook comes back from the records team.

Main options:

- `dofile()` names the do-file.
- `dataset1()` names the dataset to correct, and `dataset2()` names the new, corrected dataset.
- `reviewer()`, `date()`, and `comments()` are written at the top of the do-file.

```stata
* These lines type what a reviewer would type in Excel. The correct value is
* 22, and the VW Diesel does have a mileage of 41
putexcel set auto_review.xlsx, modify sheet(mpg_fix)
putexcel K2 = 22
putexcel L2 = "Extra zero"
putexcel G3 = "OK"
putexcel close

* Write the do-file, read it, and run it
assertlist_replace, excel(auto_review) dofile(auto_corrections) ///
    dataset1(auto_with_error) dataset2(auto_corrected)
type auto_corrections.do
do auto_corrections.do

* Check again. The VW Diesel was marked OK, so it is not listed
assertlist mpg < 40, idlist(make) list(mpg) reviewed(auto_review)
```

This is the correction in `auto_corrections.do`:

```stata
* Replacements made because:
* Failed assertion: mpg < 40 / Tag: Mileage should be under 40  
* Note: Extra zero
replace mpg = 22 if  make == "AMC Concord"
```

## Installation

In Stata, type:

```stata
net install assertlist, from("https://raw.githubusercontent.com/BiostatGlobalConsulting/assertlist/master") replace
```

If you installed these programs earlier by copying the files, delete the old copies first, or Stata may use them instead. Type `which assertlist, all` to see every copy.

If Stata cannot reach GitHub, install the files by hand:

1. Download the files: on GitHub, choose **Code** and then **Download ZIP**, or clone the repository.
2. Put the four `.ado` files and the four `.sthlp` files in a folder on Stata's ado-path. Type `adopath` in Stata to see the folders. The one marked PERSONAL is a good choice.
   Or keep them in their own folder and add it in each Stata session: `adopath ++ "C:/my folder/assertlist"`
3. Type `which assertlist` in Stata to check that it finds the program.

## Getting started

Type `help assertlist` in Stata. For a longer demonstration, move to an empty folder with `cd`, copy the demo file there, and run it:

```stata
net get assertlist, from("https://raw.githubusercontent.com/BiostatGlobalConsulting/assertlist/master")
do assertlist_demo.do
```

If you downloaded the files by hand, run the demo from the folder where you put it, such as `do "C:/my folder/assertlist/assertlist_demo.do"`.

## Article

Dale A. Rhoda and Mary Kay Trimner are preparing an article about these commands for submission to the *Stata Journal*. Until it appears, you can cite this repository:

> Mary Kay Trimner and Dale A. Rhoda. *assertlist: Stata commands to list observations that contradict an assertion, and correct them.* Biostat Global Consulting. https://github.com/BiostatGlobalConsulting/assertlist

**Citation for the article:** [to be added when the article appears]

## History

The first version of `assertlist` was written in 2010, and the commands were presented at the 2018 Stata Conference in Columbus, Ohio.

## License

The commands are available under the [MIT License](LICENSE).
