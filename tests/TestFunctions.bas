Attribute VB_Name = "TestFunctions"
Option Explicit

Public Sub RunTests()
    Dim wb As Workbook, ws As Worksheet, savedError As Long, savedMessage As String
    On Error GoTo Failed
    Set wb = Application.Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    ws.Range("A1").Value = "A": ws.Range("B1").Value = "Red"
    ws.Range("A2").Value = "B": ws.Range("B2").Value = "Blue"
    ws.Range("A3").Value = "A": ws.Range("B3").Value = "Green"
    ws.Range("D1").Value = "Demo Private Limited"
    ws.Range("D2").Value = "Sample Trading"
    ws.Range("F1").Value = "alpha" & vbTab & "beta" & vbLf & "gamma"
    Check MultipleLookup("A", ws.Range("A1:B3")) = "Red,Green", "multiple lookup"
    Check IsError(MultipleLookup("missing", ws.Range("A1:B3"))), "no match"
    Check IsError(MultipleLookup("A", ws.Range("A1:B3"), 3)), "invalid column"
    Check FuzzyLookup("Demo PVT LTD", ws.Range("D1:D2")) = "Demo Private Limited", "fuzzy normalization"
    Check IsError(FuzzyLookup("unrelated", ws.Range("D1:D2"), 100)), "fuzzy no match"
    Check InputMonth(DateSerial(2026, 4, 1)) = 1, "April"
    Check InputMonth(DateSerial(2027, 3, 31)) = 12, "March"
    Check GetMonthName(12) = "March", "financial month name"
    Check IsError(GetMonthName(0)), "invalid month"
    Check IsPANNumber("ZZZPZ0000Z"), "PAN syntax"
    Check Not IsPANNumber("!ZZPZ0000Z"), "PAN punctuation"
    Check IsGSTNumber("99ZZZPZ0000Z1ZZ"), "GST syntax"
    Check IsGSTChecksumValid("99ZZZPZ0000Z1ZZ"), "GST checksum"
    Check Not IsGSTChecksumValid("99ZZZPZ0000Z1Z0"), "GST bad checksum"
    Check IsIFSCCode("ZZZZ0DEMO00"), "IFSC syntax"
    Check Not IsIFSCCode("!ZZZ0DEMO00"), "IFSC punctuation"
    Check IsTANNumber("ZZZZ00000Z"), "TAN syntax"
    Check Not IsTANNumber("ZZZZ0000AZ"), "TAN invalid"
    Check ConvertToINRWords(0) = "Zero Rupees", "zero INR"
    Check ConvertToINRWords(1.25) = "One Rupees and Twenty Five Paise", "paise"
    Check ConvertToINRWords(-100000) = "Minus One Lakh Rupees", "negative lakh"
    Check IsError(ConvertToINRWords(1000000000#)), "out of range"
    Check WordCount(ws.Range("F1")) = 3, "whitespace"
    Check WordCount(ws.Range("F2")) = 0, "empty cell"
    Check WorksheetCount(wb.Name) = 1, "sheet count"
    wb.Close SaveChanges:=False
    MsgBox "All 25 checks passed."
    Exit Sub
Failed:
    savedError = Err.Number: savedMessage = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    On Error GoTo 0
    Err.Raise savedError, "RunTests", savedMessage
End Sub

Private Sub Check(ByVal condition As Boolean, ByVal label As String)
    If Not condition Then Err.Raise vbObjectError + 701, "TestFunctions", "Failed: " & label
End Sub
