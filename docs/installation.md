# Install from reviewed VBA source

Use a disposable desktop Excel workbook on an approved machine. Excel's
browser version cannot run VBA. The Windows and Mac steps below are the
intended procedure; see the [validation record](runtime-validation.md) for
the versions actually tested.

1. Review the seven `.bas` files in `src/` and start with an empty workbook.
   On Windows, open **Developer > Visual Basic**. On Mac, use **Tools > Macro
   > Visual Basic Editor** or **Developer > Visual Basic**.
2. In the Visual Basic Editor, select the new workbook's project and import
   the seven files via **File > Import File**. Choose **Debug > Compile
   VBAProject**. If Excel reports a compile error or missing reference,
   stop and record it before saving a distribution copy.
3. To run the tests, import `tests/TestFunctions.bas` into the same disposable
   workbook and run `TestFunctions.RunTests`. Keep the tests in this
   disposable copy. The test supplies its own fictional cells.
4. Prepare the demonstration in a fresh book with the same seven
   modules. Enter the formulas and fictional input shown in the
   [function reference](function-reference.md), then save as **Excel
   Macro-Enabled Workbook** (`.xlsm`). Prepare the reusable add-in in a
   second, blank workbook with those seven modules, and save it as
   **Excel Add-In** (`.xlam`) under a new filename.
5. On Windows, use **File > Options > Add-ins**, select **Excel Add-ins**
   under **Manage**, and choose **Go > Browse**. On Mac, open **Tools >
   Excel Add-ins** and browse to the new file. Load the add-in only when
   local macro policy permits it. Try `=GetMonthName(12)` in a separate
   workbook. The expected result is `March`.
6. To remove the add-in, uncheck it in the same dialog. For an upgrade,
   keep the previous file as a backup, disable it first, and install the
   new file with a distinct name before testing the affected workbooks.

Keep Excel's macro protections in place. A download that Excel or your
organization blocks should be reviewed with your administrator. Use an
approved signing and distribution process if your organization requires it.
See [Microsoft macro security](https://support.microsoft.com/en-us/excel/change-macro-security-settings-in-excel)
and [VBA module import on Mac](https://support.microsoft.com/en-gb/excel/import-and-shape-data-in-excel-for-mac-power-query).

The manual procedure replaces the old automatic installer. It lets you
control what enters the new workbook and when a registered add-in changes.
