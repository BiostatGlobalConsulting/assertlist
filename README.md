# assertlist

Stata commands for data cleaning. `assertlist` lists the observations that contradict an assertion, on the screen or in an Excel workbook where someone can type corrections. If a value turns out to be right, the reviewer can record that in the workbook, too.

| Command | What it does |
|---|---|
| `assertlist` | Lists the rows that contradict an assertion |
| `assertlist_cleanup` | Makes the workbook easier to read |
| `assertlist_export_ids` | Adds a sheet with one row for each dataset row that failed any assertion |
| `assertlist_replace` | Turns the corrections typed in the workbook into a .do file |

## Requirements

Stata 16 or later.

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
