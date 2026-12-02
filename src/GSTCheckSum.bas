Attribute VB_Name = "GSTCheckSum"
Option Explicit

Public Function IsGSTChecksumValid(ByVal GSTNumber As String) As Boolean

    Const CHARSET As String = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ"

    Dim gst As String
    Dim i As Long
    Dim charValue As Long
    Dim factor As Long
    Dim product As Long
    Dim total As Long
    Dim remainder As Long
    Dim checkIndex As Long
    Dim expectedCheck As String

    gst = UCase$(Trim$(GSTNumber))

    If Not IsGSTNumber(gst) Then Exit Function

    ' Ensure all characters belong to the base-36 charset.
    For i = 1 To 15
        If InStr(1, CHARSET, Mid$(gst, i, 1), vbBinaryCompare) = 0 Then
            Exit Function
        End If
    Next i

    ' Basic GSTIN structure validation.
    If Not (Left$(gst, 2) Like "##") Then Exit Function
    If Not (Mid$(gst, 3, 5) Like "[A-Z][A-Z][A-Z][A-Z][A-Z]") Then Exit Function
    If Not (Mid$(gst, 8, 4) Like "####") Then Exit Function
    If Not (Mid$(gst, 12, 1) Like "[A-Z]") Then Exit Function
    If Mid$(gst, 14, 1) <> "Z" Then Exit Function

    ' MOD-36 checksum over the first 14 characters.
    factor = 2
    total = 0

    For i = 14 To 1 Step -1

        charValue = InStr(1, CHARSET, Mid$(gst, i, 1), vbBinaryCompare) - 1
        product = charValue * factor

        total = total + (product \ 36) + (product Mod 36)

        If factor = 2 Then
            factor = 1
        Else
            factor = 2
        End If

    Next i

    remainder = total Mod 36
    checkIndex = (36 - remainder) Mod 36

    expectedCheck = Mid$(CHARSET, checkIndex + 1, 1)

    IsGSTChecksumValid = _
        (Right$(gst, 1) = expectedCheck)

End Function
