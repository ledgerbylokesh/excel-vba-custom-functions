Attribute VB_Name = "FuzzyLookupFormula"

Option Explicit

' Returns the closest match from a one-column or one-row range.
' MinimumSimilarity is expressed as a percentage (0 to 100).
Public Function FuzzyLookup( _
    ByVal LookupValue As String, _
    ByVal LookupRange As Range, _
    Optional ByVal MinimumSimilarity As Double = 75 _
) As Variant

    Dim cell As Range
    Dim target As String, candidate As String
    Dim score As Double, bestScore As Double
    Dim bestMatch As String
    Dim found As Boolean

    If MinimumSimilarity < 0 Or MinimumSimilarity > 100 Then
        FuzzyLookup = CVErr(xlErrValue)
        Exit Function
    End If

    If LookupRange.Areas.Count <> 1 Then
        FuzzyLookup = CVErr(xlErrValue)
        Exit Function
    End If

    If LookupRange.Rows.Count > 1 And _
       LookupRange.Columns.Count > 1 Then
        FuzzyLookup = CVErr(xlErrValue)
        Exit Function
    End If

    target = NormalizeCompanyName(LookupValue)
    If Len(target) = 0 Then
        FuzzyLookup = CVErr(xlErrNA)
        Exit Function
    End If

    bestScore = -1

    For Each cell In LookupRange.Cells
        If Not IsError(cell.Value2) Then
            If Not IsNull(cell.Value2) Then
                If Len(CStr(cell.Value2)) > 0 Then

                    candidate = NormalizeCompanyName(CStr(cell.Value2))
                    If Len(candidate) > 0 Then
                        score = SimilarityScore(target, candidate)

                        If score > bestScore Then
                            bestScore = score
                            bestMatch = CStr(cell.Value2)
                            found = True
                        End If

                        If bestScore = 100 Then Exit For
                    End If
                End If
            End If
        End If
    Next cell

    If found And bestScore >= MinimumSimilarity Then
        FuzzyLookup = bestMatch
    Else
        FuzzyLookup = CVErr(xlErrNA)
    End If

End Function

Private Function NormalizeCompanyName(ByVal s As String) As String
    Dim words() As String
    Dim i As Long, result As String
    Dim Word As String

    s = UCase$(Trim$(s))
    s = Replace(s, "&", " AND ")
    s = Replace(s, ".", " ")
    s = Replace(s, ",", " ")
    s = Replace(s, "-", " ")
    s = Replace(s, "/", " ")
    s = Application.WorksheetFunction.Trim(s)

    If Len(s) = 0 Then Exit Function

    words = Split(s, " ")

    For i = LBound(words) To UBound(words)
        Word = words(i)

        Select Case Word
            Case "PVT"
                Word = "PRIVATE"
            Case "LTD"
                Word = "LIMITED"
        End Select

        If Len(result) > 0 Then result = result & " "
        result = result & Word
    Next i

    NormalizeCompanyName = result
End Function

Private Function SimilarityScore( _
    ByVal a As String, ByVal b As String _
) As Double

    Dim distance As Long
    Dim maxLength As Long

    maxLength = Len(a)
    If Len(b) > maxLength Then maxLength = Len(b)

    If maxLength = 0 Then
        SimilarityScore = 100
        Exit Function
    End If

    distance = LevenshteinDistance(a, b)
    SimilarityScore = 100# * (1# - CDbl(distance) / maxLength)
End Function

Private Function LevenshteinDistance( _
    ByVal a As String, ByVal b As String _
) As Long

    Dim previous() As Long, current() As Long
    Dim i As Long, j As Long
    Dim cost As Long, deletion As Long
    Dim insertion As Long, substitution As Long
    Dim n As Long, m As Long

    n = Len(a)
    m = Len(b)

    If n = 0 Then
        LevenshteinDistance = m
        Exit Function
    End If

    If m = 0 Then
        LevenshteinDistance = n
        Exit Function
    End If

    ReDim previous(0 To m)
    ReDim current(0 To m)

    For j = 0 To m
        previous(j) = j
    Next j

    For i = 1 To n
        current(0) = i

        For j = 1 To m
            If Mid$(a, i, 1) = Mid$(b, j, 1) Then
                cost = 0
            Else
                cost = 1
            End If

            deletion = previous(j) + 1
            insertion = current(j - 1) + 1
            substitution = previous(j - 1) + cost

            current(j) = deletion
            If insertion < current(j) Then current(j) = insertion
            If substitution < current(j) Then current(j) = substitution
        Next j

        For j = 0 To m
            previous(j) = current(j)
        Next j
    Next i

    LevenshteinDistance = previous(m)
End Function
