Attribute VB_Name = "IdentifierValidation"
Option Explicit

Public Function IsPANNumber(ByVal InputPAN As String) As Boolean
    Dim s As String
    s = UCase$(Trim$(InputPAN))
    If Not s Like "[A-Z][A-Z][A-Z][A-Z][A-Z]####[A-Z]" Then Exit Function
    IsPANNumber = InStr(1, "PHCFALTBJGE", Mid$(s, 4, 1), vbBinaryCompare) > 0
End Function

Public Function IsTANNumber(ByVal TANNo As String) As Boolean
    IsTANNumber = UCase$(Trim$(TANNo)) Like "[A-Z][A-Z][A-Z][A-Z]#####[A-Z]"
End Function

Public Function IsIFSCCode(ByVal IFSC As String) As Boolean
    IsIFSCCode = UCase$(Trim$(IFSC)) Like "[A-Z][A-Z][A-Z][A-Z]0[A-Z0-9][A-Z0-9][A-Z0-9][A-Z0-9][A-Z0-9][A-Z0-9]"
End Function

Public Function IsGSTNumber(ByVal InputGSTN As String) As Boolean
    Dim s As String
    s = UCase$(Trim$(InputGSTN))
    If Not s Like "##[A-Z][A-Z][A-Z][A-Z][A-Z]####[A-Z][1-9A-Z]Z[A-Z0-9]" Then Exit Function
    IsGSTNumber = IsPANNumber(Mid$(s, 3, 10))
End Function
