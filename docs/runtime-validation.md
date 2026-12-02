# Desktop Excel validation

The desktop checks below ran on 2 December 2026 in Microsoft Excel for Mac
16.115.3 (26112915).

| Check | Result |
| --- | --- |
| Original function names | All 12 were found in a local copy of the legacy workbook. See [the release audit](release-audit.md) for behaviour and signature changes. |
| Static source checks | GitHub Actions passed on the v0.1.0 source preview. |
| Demonstration workbook | The rebuilt XLSM opened in desktop Excel and loaded its seven sanitized modules. |
| VBA assertions | All 25 passed in a separate workbook built with the same seven modules and the test module. |
| Add-in | The rebuilt XLAM loaded through Excel Add-ins. In a fresh workbook, `=GetMonthName(12)` returned `March`. |
| Desktop Excel for Windows | Pending. |

The demonstration workbook and add-in passed structural inspection for
credentials, personal metadata, external links, and hidden user data. The
public release contains the VBA source, documentation, and fictional fixtures.
The verified workbook and add-in are local. The original workbook and its VBA
project were excluded from the repository and release.

## Run the desktop checks

Import all seven source modules and `tests/TestFunctions.bas` into a fresh
workbook. In the Visual Basic Editor, choose `Debug > Compile VBAProject`,
then run `TestFunctions.RunTests`. The macro stops at the first failure and
names it. A success dialog reports that all 25 assertions passed. Record the
Excel build, platform, and actual result. Repeat the installation smoke test
with an add-in containing the seven source modules.
