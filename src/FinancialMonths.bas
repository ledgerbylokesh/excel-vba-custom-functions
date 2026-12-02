Attribute VB_Name = "FinancialMonths"
Option Explicit

Public Function InputMonth(ByVal InputDate As Date) As Integer
    InputMonth = ((Month(InputDate) + 8) Mod 12) + 1
End Function

Public Function GetMonthName(ByVal MonthNo As Long) As Variant
    Dim names As Variant
    names = Array("April", "May", "June", "July", "August", "September", "October", "November", "December", "January", "February", "March")
    If MonthNo < 1 Or MonthNo > 12 Then
        GetMonthName = CVErr(xlErrValue)
    Else
        GetMonthName = names(MonthNo - 1)
    End If
End Function
