Attribute VB_Name = "modRefs"
Option Explicit

' Excel Auditor
' Finds the cell references written in a formula and where each one sits in the
' formula text. The tracer uses this to list precedents left to right and to
' highlight the selected one. Excel's tracer arrows still decide WHICH cells are
' precedents; this only works out the order and the position in the text.

' Every piece of the formula that could be a reference, left to right, as
' Array(start position (1-based), length, text). Skips text in "quotes",
' numbers, and function names. Some pieces won't turn out to be references;
' RefTokens filters those out by asking Excel.
Public Function FormulaRefTokens(ByVal sFormula As String) As Collection
    Dim colOut As New Collection
    Dim n As Long, i As Long, j As Long, iStart As Long, iDepth As Long
    Dim ch As String, sTok As String

    n = Len(sFormula)
    i = 1
    Do While i <= n
        ch = Mid$(sFormula, i, 1)

        If ch = """" Then
            i = SkipQuoted(sFormula, i, """")           ' text in quotes is never a reference

        ElseIf IsRefStart(ch) Then
            iStart = i
            Do While i <= n
                ch = Mid$(sFormula, i, 1)
                If ch = "'" Then
                    i = SkipQuoted(sFormula, i, "'")    ' 'Sheet name with spaces'
                ElseIf ch = "[" Then
                    iDepth = 0                          ' [Book.xlsx] or Table1[Column]
                    Do While i <= n
                        ch = Mid$(sFormula, i, 1)
                        If ch = "[" Then iDepth = iDepth + 1
                        If ch = "]" Then iDepth = iDepth - 1
                        i = i + 1
                        If iDepth = 0 Then Exit Do
                    Loop
                ElseIf IsRefChar(ch) Then
                    i = i + 1
                Else
                    Exit Do
                End If
            Loop
            sTok = Mid$(sFormula, iStart, i - iStart)

            ' A name followed by "(" is a function, not a reference.
            j = i
            Do While Mid$(sFormula, j, 1) = " "
                j = j + 1
            Loop
            If Mid$(sFormula, j, 1) <> "(" And Not IsNumeric(sTok) Then
                colOut.Add Array(iStart, Len(sTok), sTok)
            End If

        Else
            i = i + 1
        End If
    Loop
    Set FormulaRefTokens = colOut
End Function

' The references in a cell's formula that Excel can resolve to a range, left to
' right, as Array(start position, length, Range).
Public Function RefTokens(ByVal rCell As Range) As Collection
    Dim colOut As New Collection, vTok As Variant, rRef As Range

    If rCell.HasFormula Then
        For Each vTok In FormulaRefTokens(rCell.Formula)
            Set rRef = ResolveRef(rCell.Worksheet, CStr(vTok(2)))
            If Not rRef Is Nothing Then colOut.Add Array(vTok(0), vTok(1), rRef)
        Next vTok
    End If
    Set RefTokens = colOut
End Function

' The range a piece of formula text refers to, worked out on the formula's own
' sheet (so A1 means that sheet's A1). Nothing if it isn't a range, for example
' a name holding a number, or a reference to a closed workbook.
Public Function ResolveRef(ByVal ws As Worksheet, ByVal sText As String) As Range
    On Error Resume Next
    Set ResolveRef = ws.Evaluate(sText)
    On Error GoTo 0
End Function

' Finds where rFind appears in a formula, given that formula's RefTokens.
' Prefers an exact match; otherwise the first reference that overlaps it
' (e.g. A3 inside SUM(A1:A10)). lStart = 0 if not found.
Public Sub LocateInFormula(ByVal colTok As Collection, ByVal rFind As Range, _
                           ByRef lStart As Long, ByRef lLen As Long)
    Dim vTok As Variant, rTok As Range

    lStart = 0
    lLen = 0
    For Each vTok In colTok
        Set rTok = vTok(2)
        If SameSheet(rTok, rFind) Then
            If rTok.Address = rFind.Address Then
                lStart = vTok(0)
                lLen = vTok(1)
                Exit Sub
            End If
        End If
    Next vTok
    For Each vTok In colTok
        Set rTok = vTok(2)
        If SameSheet(rTok, rFind) Then
            If Not Intersect(rTok, rFind) Is Nothing Then
                lStart = vTok(0)
                lLen = vTok(1)
                Exit Sub
            End If
        End If
    Next vTok
End Sub

Public Function SameSheet(ByVal a As Range, ByVal b As Range) As Boolean
    SameSheet = (a.Worksheet.Name = b.Worksheet.Name) And _
                (a.Worksheet.Parent.Name = b.Worksheet.Parent.Name)
End Function

' ---------------------------------------------------------------------------
' Helpers
' ---------------------------------------------------------------------------
' i is on an opening quote; returns the position just after the closing one.
' A doubled quote inside is an escaped quote, not the end.
Private Function SkipQuoted(ByVal s As String, ByVal i As Long, ByVal q As String) As Long
    i = i + 1
    Do While i <= Len(s)
        If Mid$(s, i, 1) = q Then
            If Mid$(s, i + 1, 1) = q Then
                i = i + 2
            Else
                SkipQuoted = i + 1
                Exit Function
            End If
        Else
            i = i + 1
        End If
    Loop
    SkipQuoted = i
End Function

Private Function IsLetter(ByVal ch As String) As Boolean
    IsLetter = (UCase$(ch) <> LCase$(ch))      ' also true for accented letters
End Function

Private Function IsRefStart(ByVal ch As String) As Boolean
    If Len(ch) <> 1 Then Exit Function
    IsRefStart = IsLetter(ch) Or (InStr(1, "0123456789$_\'[", ch) > 0)
End Function

Private Function IsRefChar(ByVal ch As String) As Boolean
    If Len(ch) <> 1 Then Exit Function
    IsRefChar = IsLetter(ch) Or (InStr(1, "0123456789$_.:!#?\", ch) > 0)
End Function
