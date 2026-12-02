Attribute VB_Name = "LookupFunctions"
Option Explicit

Public Function MultipleLookup(ByVal LookupValue As String, ByVal LookupRange As Range, Optional ByVal ColumnNumber As Long = 2) As Variant
    Dim i As Long, result As String, key As Variant, item As Variant, found As Boolean
    If LookupRange.Areas.Count <> 1 Or ColumnNumber < 1 Or ColumnNumber > LookupRange.Columns.Count Then
        MultipleLookup = CVErr(xlErrValue): Exit Function
    End If
    For i = 1 To LookupRange.Rows.Count
        key = LookupRange.Cells(i, 1).Value2
        If Not IsError(key) Then
            If StrComp(CStr(key), LookupValue, vbBinaryCompare) = 0 Then
                item = LookupRange.Cells(i, ColumnNumber).Value2
                If IsError(item) Then
                    MultipleLookup = item: Exit Function
                End If
                If found Then result = result & ","
                result = result & CStr(item)
                found = True
            End If
        End If
    Next i
    If found Then
        MultipleLookup = result
    Else
        MultipleLookup = CVErr(xlErrNA)
    End If
End Function
