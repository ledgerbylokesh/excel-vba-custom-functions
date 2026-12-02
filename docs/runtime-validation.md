# Desktop Excel validation

| Check | Result |
| --- | --- |
| Static inventory | Seven source modules, twelve worksheet functions and 25 original assertions present |
| Desktop Excel for macOS | Compilation and execution pending |
| Desktop Excel for Windows | Compilation and execution pending |
| Installer and add-in load | Pending desktop verification |

Run `Debug > Compile VBAProject` after importing the seven source modules
and `tests/TestFunctions.bas` into a new disposable workbook. Run
`TestFunctions.RunTests`. The macro stops at the first failure and names it.
A success dialog reports all 25 assertions passed. Record Excel version,
platform and the actual outcome. Repeat the installation smoke test with a
fresh workbook that contains only the seven source modules.
