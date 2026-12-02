Attribute VB_Name = "TextAndWorkbook"
Option Explicit

Public Function WordCount(ByVal InputValue As Range) As Variant
    Dim s As String
    If InputValue.CountLarge <> 1 Then
        WordCount = CVErr(xlErrValue): Exit Function
    End If
    If IsError(InputValue.Value2) Then
        WordCount = InputValue.Value2: Exit Function
    End If
    s = CStr(InputValue.Value2)
    s = Replace(s, vbTab, " ")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, ChrW(160), " ")
    s = Application.WorksheetFunction.Trim(s)
    If Len(s) = 0 Then
        WordCount = 0
    Else
        WordCount = UBound(Split(s, " ")) + 1
    End If
End Function

Public Function WorksheetCount(Optional ByVal InputValue As String = "") As Variant
    Dim wb As Workbook, caller As Range
    Application.Volatile
    On Error GoTo NotFound
    If Len(InputValue) > 0 Then
        Set wb = Application.Workbooks(InputValue)
    Else
        If TypeName(Application.Caller) = "Range" Then
            Set caller = Application.Caller
            Set wb = caller.Worksheet.Parent
        Else
            Set wb = Application.ActiveWorkbook
        End If
    End If
    If wb Is Nothing Then GoTo NotFound
    ' Preserve the original function's behavior: all Sheets, including chart sheets.
    WorksheetCount = wb.Sheets.Count
    Exit Function
NotFound:
    WorksheetCount = CVErr(xlErrRef)
End Function
