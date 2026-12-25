# Excel Data Cleaning Workflow

A fixed order of steps for turning a messy spreadsheet into a clean, validated table in Excel, so the same job does not have to be reinvented for every new export.

## The problem

Raw exports from a CRM, an ERP or a web form arrive with the same four problems every time:

- **Duplicates**: the same record entered or exported more than once.
- **Blanks**: empty cells that quietly break counts, averages and pivot tables.
- **Inconsistent values**: `Egypt`, `EG` and `egypt` counted as three different countries, stray spaces, numbers stored as text, dates stored as text.
- **Fields that fail their own rules**: a date in the future, a negative quantity, an email with no `@`.

Cleaning this by hand is slow, and worse, it is unrepeatable: the next export starts from zero. This workflow makes the cleaning explicit and ordered, so it can be repeated and checked by someone else.

## The workflow

The order matters. Each step assumes the one before it has already run.

1. **Keep the raw file untouched.** Work on a copy and keep the original in a `raw/` folder. Every later check compares against it.
2. **Profile before changing anything.** Note the row and column count, then measure the problems instead of guessing: `COUNTBLANK` per column, `COUNTIF` for duplicate keys, `COUNTIF` for values outside the allowed list, and a check that numeric columns are really numeric.
3. **Remove duplicates.** Use Data > Remove Duplicates on a defined key, the customer ID or the order ID plus line number, not on the whole row by default: two real orders can share every visible value. Record how many rows were removed.
4. **Handle blanks.** Find them with Go To Special > Blanks. Then decide per column: fill from a rule, flag the row for review, or drop it. Write the decision down, because a filled blank is an assumption.
5. **Standardise the values.** `TRIM` for stray spaces, `CLEAN` for non-printing characters, `PROPER` or `UPPER` for names, Find & Replace for variant spellings and abbreviations, Text to Columns for combined fields, and a real date conversion instead of a text date.
6. **Validate the fields.** Data > Data Validation for allowed lists and ranges, Conditional Formatting to surface violations, and `COUNTIF` against a reference list for fields like country or category.
7. **Log the changes.** Keep a change log with the count before and after each step. Without it, nobody can tell whether a drop in totals is a fix or a mistake.
8. **Check the result.** Row count matches expectation, removed duplicates explain the difference in the totals, no blanks remain in required columns, and every validated column passes.

## The checks worth keeping

| Check | Formula or feature |
|---|---|
| Blank cells in a required column | `=COUNTBLANK(range)` |
| Duplicate records on the key | `=COUNTIF(key_range, key)>1`, then filter on TRUE |
| Values outside an allowed list | Data Validation, plus `=COUNTIF(list_range, value)=0` to find the failures |
| Numbers stored as text | `ISNUMBER`, or the green error marker in the corner of the cell |
| Whitespace that breaks grouping | `=LEN(A2)=LEN(TRIM(A2))` should be TRUE for every row |
| Totals after cleaning | Sum the raw column and the cleaned column, then explain the difference by the rows removed |

## A worked example

The same steps applied to a real file, with the numbers before and after each one, are in the Superstore project: `notebooks/File_Cleaning.ipynb` there takes a 10,019-row export with 25 duplicate rows, 160 missing values, 11 spellings of one ship mode and three discount formats, and ends with 9,962 rows and no nulls. The tool there is Python and pandas rather than Excel, but the order of the steps is the same.

## Tools

- **Excel**: Remove Duplicates, Go To Special, `TRIM` / `CLEAN` / `PROPER`, Text to Columns, Find & Replace, Data Validation, Conditional Formatting, `COUNTIF` / `COUNTBLANK`.

## How to use it

Read the eight steps in order and apply them to a copy of the file. Steps 2, 7 and 8 are the ones that make the result checkable, so keep their numbers in the change log.

## Repository contents

| Path | What it is |
|---|---|
| `README.md` | The workflow, the checks and a worked example |

This repository documents the method. The spreadsheet it was developed on is not included.
