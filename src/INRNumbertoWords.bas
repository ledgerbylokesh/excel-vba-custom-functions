Attribute VB_Name = "INRNumbertoWords"
Option Explicit

Public Function ConvertToINRWords(ByVal MyNumber As Double) As Variant
    Dim rounded As Currency, whole As Long, paise As Long, words As String, signText As String
    If Abs(MyNumber) >= 999999999.995 Then
        ConvertToINRWords = CVErr(xlErrNum): Exit Function
    End If
    rounded = CCur(Application.WorksheetFunction.Round(Abs(MyNumber), 2))
    If rounded > 999999999.99@ Then
        ConvertToINRWords = CVErr(xlErrNum): Exit Function
    End If
    whole = Fix(rounded)
    paise = CLng((rounded - whole) * 100)
    If MyNumber < 0 And rounded <> 0 Then signText = "Minus "
    Dim crore As Long, lakh As Long, thousand As Long, hundred As Long, remainder As Long
    crore = whole \ 10000000
    lakh = (whole \ 100000) Mod 100
    thousand = (whole \ 1000) Mod 100
    hundred = (whole \ 100) Mod 10
    remainder = whole Mod 100
    If crore > 0 Then words = words & GetTwoDigitWords(CInt(crore)) & " Crore "
    If lakh > 0 Then words = words & GetTwoDigitWords(CInt(lakh)) & " Lakh "
    If thousand > 0 Then words = words & GetTwoDigitWords(CInt(thousand)) & " Thousand "
    If hundred > 0 Then words = words & GetTwoDigitWords(CInt(hundred)) & " Hundred "
    If remainder > 0 Then words = words & GetTwoDigitWords(CInt(remainder))
    If Len(Trim$(words)) = 0 Then words = "Zero"
    words = signText & Trim$(words) & " Rupees"
    If paise > 0 Then words = words & " and " & GetTwoDigitWords(CInt(paise)) & " Paise"
    ConvertToINRWords = words
End Function

Private Function GetTwoDigitWords(ByVal Number As Integer) As String
Dim Units() As String, Teens() As String, Tens() As String, Zero As String
Units = Split("One Two Three Four Five Six Seven Eight Nine", " ")
Teens = Split("Eleven Twelve Thirteen Fourteen Fifteen Sixteen Seventeen Eighteen Nineteen", " ")
Tens = Split("Ten Twenty Thirty Forty Fifty Sixty Seventy Eighty Ninety", " ")
Select Case Number
    Case 1 To 9
        GetTwoDigitWords = Units(Number - 1)
    Case 10
        GetTwoDigitWords = "Ten"
    Case 11 To 19
        GetTwoDigitWords = Teens(Number - 11)
    Case 20 To 99
        GetTwoDigitWords = Tens(Int(Number / 10) - 1)
        If Number Mod 10 > 0 Then GetTwoDigitWords = GetTwoDigitWords & " " & Units((Number Mod 10) - 1)
    Case 0
    GetTwoDigitWords = Zero
End Select
End Function
