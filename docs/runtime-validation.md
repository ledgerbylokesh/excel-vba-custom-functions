# Desktop Excel validation

| Check | Result |
| --- | --- |
| Original function names | All 12 found in a local copy of the legacy workbook. See [the release audit](release-audit.md) for behaviour and signature changes. |
| Static inventory | Seven source modules, twelve worksheet functions and 25 assertions present. The v0.1.0 source preview passed GitHub Actions. |
| Desktop Excel for macOS | Excel rejected the generated demonstration workbook as an invalid format on 2 December 2026. Compilation remains pending. |
| Desktop Excel for Windows | Pending. |
| VBA assertions | 0 of 25 executed in desktop Excel. |
| Add-in | The generated candidate passed structural inspection. Desktop installation and loading remain pending. |

The release includes VBA source, documentation and fictional fixtures. The
workbook and add-in candidates remain local. The original workbook and its
VBA project were excluded from the new repository and release.

## Run the desktop checks

Run `Debug > Compile VBAProject` after importing all seven source modules and
`tests/TestFunctions.bas` into a fresh disposable workbook. Run
`TestFunctions.RunTests`. The macro stops at the first failure and names it.
A success dialog reports that all 25 assertions passed. Record the Excel
version, platform and actual outcome. Repeat the installation smoke test
with a fresh add-in containing only the seven source modules.
