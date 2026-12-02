# Excel Custom Functions & VBA Toolkit

Use twelve worksheet functions for the Excel jobs that get repetitive:
fetching every match, comparing similar company names, finding an April-March
fiscal month, writing rupee amounts in words, and checking identifier format.

Try `=InputMonth(DATE(2026,4,1))` for the first fiscal month, or
`=GetMonthName(12)` for March. With the fictional lookup data,
`=MultipleLookup("A",A2:B4,2)` returns `Red,Green`.

## Get started

Read the [installation guide](docs/installation.md), then review the seven
`.bas` modules in `src/` and import them into a fresh workbook. A desktop
edition of Excel and permission to run VBA are required. Excel for the web
cannot run the functions.

- [Function reference and expected results](docs/function-reference.md)
- [Fictional lookup samples](examples/lookup-data.csv)
- [Desktop test macro](tests/TestFunctions.bas)
- [Desktop validation record](docs/runtime-validation.md)
- [Release audit](docs/release-audit.md)
- [The original Excel functions write-up](https://lokeshbudhrani.com/blog/custom-excel-functions-vba/)

## What the checks mean

`python tools/verify.py` checks the source layout and discovers the 25 test
assertions. The test macro runs those assertions separately inside Excel.
See the validation record for the platforms tested. Use the format checks
for input review and confirm actual registrations and bank details with the
appropriate official service.

The source is available under the [MIT license](LICENSE).
