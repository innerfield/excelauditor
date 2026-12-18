Attribute VB_Name = "modFormats"
Option Explicit

' Excel Auditor
' Formatting shortcuts. Each cycle looks at the active cell, finds where it is in
' the list, and applies the next item to the whole selection (anything not in the
' list starts at the first item). The lists come from saved settings
' (modKeys.ListSetting); the values below are only the defaults.

' Number formats, | between items. "" inside a VBA string is one quote mark.
Private Const DEF_NUMBER As String = "#,##0_);(#,##0);""-""_)|#,##0.0_);(#,##0.0);""-""_)|#,##0.00_);(#,##0.00);""-""_)"
Private Const DEF_PERCENT As String = "0.0%_);(0.0%);""-""_)|0.00%_);(0.00%);""-""_)|0%_);(0%);""-""_)"
Private Const DEF_MULTIPLE As String = "0.0""x""_);(0.0""x"");""-""_)|0.00""x""_);(0.00""x"");""-""_)|0""x""_);(0""x"");""-""_)"
Private Const DEF_YEAR As String = "0""A""|0""E""|0"

' Excel sometimes rewrites a format slightly when it's applied. This remembers what
' Excel reported back, so the cycle still recognizes the format next time.
Private mSeenFormats As Collection

' ---------------------------------------------------------------------------
' Default colors (-1 means "no fill")
' ---------------------------------------------------------------------------
Private Function DefBlueBlack() As String
    DefBlueBlack = RGB(0, 0, 0) & "|" & RGB(0, 0, 255)                          ' black, blue
End Function

Private Function DefFontCycle() As String
    DefFontCycle = RGB(128, 0, 128) & "|" & RGB(0, 128, 0) & "|" & _
                   RGB(255, 0, 0) & "|" & RGB(255, 255, 255)                     ' purple, green, red, white
End Function

Private Function DefFill() As String
    DefFill = RGB(255, 255, 204) & "|" & RGB(217, 217, 217) & "|-1"            ' light yellow, light gray, none
End Function

Private Function DefAutoColor() As String
    DefAutoColor = RGB(0, 0, 255) & "|" & RGB(0, 0, 0) & "|" & RGB(0, 128, 0)  ' input, formula, link
End Function

' Every list the settings dialog can edit:
' Array(setting id, label, "format" or "color", default, preview samples, row names)
' Preview samples are numbers separated by ; (format lists only). Row names fix the
' number of colors and label each one (color lists only); blank = up to 6, numbered.
Public Function ListCatalog() As Variant
    ListCatalog = Array( _
        Array("NumberFormats", "Number", "format", DEF_NUMBER, "1234.5;-1234.5;0", ""), _
        Array("PercentFormats", "Percent", "format", DEF_PERCENT, "0.256;-0.04;0", ""), _
        Array("MultipleFormats", "Multiple", "format", DEF_MULTIPLE, "8.25;12;0", ""), _
        Array("YearFormats", "Year", "format", DEF_YEAR, "2026", ""), _
        Array("AutoColors", "Autocolor", "color", DefAutoColor(), "", "Input|Formula|Link"), _
        Array("BlueBlackColors", "Black / blue", "color", DefBlueBlack(), "", ""), _
        Array("FontCycleColors", "Font color cycle", "color", DefFontCycle(), "", ""), _
        Array("FillColors", "Fill cycle", "color", DefFill(), "", ""))
End Function

' Shown when a shortcut can't do its job, e.g. on a protected sheet.
Private Sub ReportError(ByVal sWhat As String)
    MsgBox "Couldn't " & sWhat & ":" & vbNewLine & Err.Description, vbExclamation, APP_NAME
End Sub

' ---------------------------------------------------------------------------
' Number format cycles
' ---------------------------------------------------------------------------
Public Sub NumberCycle()
    CycleNumberFormat "NumberFormats", DEF_NUMBER
End Sub

Public Sub PercentCycle()
    CycleNumberFormat "PercentFormats", DEF_PERCENT
End Sub

Public Sub MultipleCycle()
    CycleNumberFormat "MultipleFormats", DEF_MULTIPLE
End Sub

Public Sub YearCycle()
    CycleNumberFormat "YearFormats", DEF_YEAR
End Sub

Public Sub IncreaseDecimal()
    RunBuiltInCommand "DecimalsIncrease", 398, "increase decimals"
End Sub

Public Sub DecreaseDecimal()
    RunBuiltInCommand "DecimalsDecrease", 399, "decrease decimals"
End Sub

' Runs one of Excel's own ribbon commands by name, falling back to its older
' toolbar ID for versions where running it by name isn't available.
Private Sub RunBuiltInCommand(ByVal sIdMso As String, ByVal lLegacyId As Long, ByVal sWhat As String)
    On Error Resume Next
    Application.CommandBars.ExecuteMso sIdMso
    If Err.Number = 0 Then Exit Sub
    Err.Clear
    Application.CommandBars.FindControl(ID:=lLegacyId).Execute
    If Err.Number = 0 Then Exit Sub
    ReportError sWhat
End Sub

Private Sub CycleNumberFormat(ByVal sListId As String, ByVal sDefault As String)
    Dim vList As Variant, sCurrent As String, iCur As Long, iNext As Long

    If TypeName(Selection) <> "Range" Then Exit Sub
    vList = ListSetting(sListId, sDefault)
    If UBound(vList) < 0 Then Exit Sub

    sCurrent = CStr(ActiveCell.NumberFormat)
    iCur = FindText(vList, sCurrent)
    If iCur < 0 Then iCur = SeenPosition(sListId, sCurrent)
    If iCur < 0 Or iCur >= UBound(vList) Then iNext = 0 Else iNext = iCur + 1

    On Error GoTo Failed
    Selection.NumberFormat = CStr(vList(iNext))
    RememberFormat sListId, CStr(ActiveCell.NumberFormat), iNext
    Exit Sub
Failed:
    ReportError "apply the number format " & CStr(vList(iNext))
End Sub

Private Function FindText(vList As Variant, ByVal sValue As String) As Long
    Dim i As Long
    FindText = -1
    For i = LBound(vList) To UBound(vList)
        If CStr(vList(i)) = sValue Then FindText = i: Exit Function
    Next i
End Function

Private Function SeenPosition(ByVal sListId As String, ByVal sFormat As String) As Long
    SeenPosition = -1
    If mSeenFormats Is Nothing Then Exit Function
    On Error Resume Next            ' not seen before: stays -1
    SeenPosition = mSeenFormats(sListId & "|" & sFormat)
    On Error GoTo 0
End Function

Private Sub RememberFormat(ByVal sListId As String, ByVal sFormat As String, ByVal iPos As Long)
    If mSeenFormats Is Nothing Then Set mSeenFormats = New Collection
    On Error Resume Next
    mSeenFormats.Remove sListId & "|" & sFormat
    mSeenFormats.Add iPos, sListId & "|" & sFormat
    On Error GoTo 0
End Sub

' ---------------------------------------------------------------------------
' Color cycles
' ---------------------------------------------------------------------------
' Font color: black <-> blue (formula vs. hard-coded input)
Public Sub BlueBlackCycle()
    CycleFontColor "BlueBlackColors", DefBlueBlack()
End Sub

' Font color: purple -> green -> red -> white
Public Sub ColorCycle()
    CycleFontColor "FontCycleColors", DefFontCycle()
End Sub

Private Sub CycleFontColor(ByVal sListId As String, ByVal sDefault As String)
    Dim vList As Variant, iCur As Long, iNext As Long

    If TypeName(Selection) <> "Range" Then Exit Sub
    vList = ListSetting(sListId, sDefault)
    If UBound(vList) < 0 Then Exit Sub

    On Error GoTo Failed
    iCur = FindColor(vList, ActiveCell.Font.Color)
    If iCur < 0 Or iCur >= UBound(vList) Then iNext = 0 Else iNext = iCur + 1
    Selection.Font.Color = CLng(Val(vList(iNext)))
    Exit Sub
Failed:
    ReportError "change the font color"
End Sub

' Fill: light yellow -> light gray -> none
Public Sub FillCycle()
    Dim vList As Variant, lCurrent As Long, iCur As Long, iNext As Long

    If TypeName(Selection) <> "Range" Then Exit Sub
    vList = ListSetting("FillColors", DefFill())
    If UBound(vList) < 0 Then Exit Sub

    On Error GoTo Failed
    If ActiveCell.Interior.ColorIndex = xlNone Then lCurrent = -1 Else lCurrent = ActiveCell.Interior.Color
    iCur = FindColor(vList, lCurrent)
    If iCur < 0 Or iCur >= UBound(vList) Then iNext = 0 Else iNext = iCur + 1

    If CLng(Val(vList(iNext))) = -1 Then
        Selection.Interior.ColorIndex = xlNone
    Else
        Selection.Interior.Color = CLng(Val(vList(iNext)))
    End If
    Exit Sub
Failed:
    ReportError "change the fill color"
End Sub

Private Function FindColor(vList As Variant, ByVal vColor As Variant) As Long
    Dim i As Long
    FindColor = -1
    If IsNull(vColor) Then Exit Function        ' selection has mixed colors
    For i = LBound(vList) To UBound(vList)
        If CLng(Val(vList(i))) = CLng(vColor) Then FindColor = i: Exit Function
    Next i
End Function

' Colors every number and formula in the selection by what it is:
' typed-in numbers (including formulas with no cell references, like =1200*1.05)
' in the input color, calculations in the formula color, and anything that
' refers to another sheet or workbook in the link color. Text is left alone.
Public Sub AutoColor()
    Dim vColors As Variant, rWork As Range, rCell As Range, sFormula As String
    Dim lInput As Long, lFormula As Long, lLink As Long

    If TypeName(Selection) <> "Range" Then Exit Sub
    Set rWork = Intersect(Selection, Selection.Worksheet.UsedRange)   ' skip the empty part of whole-column selections
    If rWork Is Nothing Then Exit Sub

    vColors = ListSetting("AutoColors", DefAutoColor())
    If UBound(vColors) < 2 Then Exit Sub
    lInput = CLng(Val(vColors(0)))
    lFormula = CLng(Val(vColors(1)))
    lLink = CLng(Val(vColors(2)))

    On Error GoTo Failed
    Application.ScreenUpdating = False
    For Each rCell In rWork.Cells
        If rCell.HasFormula Then
            sFormula = WithoutText(rCell.Formula)   ' ignore anything inside "quotes"
            If InStr(1, sFormula, "!") > 0 Then
                rCell.Font.Color = lLink
            ElseIf sFormula Like "*[A-Za-z]*" Then
                rCell.Font.Color = lFormula
            Else
                rCell.Font.Color = lInput
            End If
        ElseIf VarType(rCell.Value) = vbDouble Or VarType(rCell.Value) = vbCurrency Then
            rCell.Font.Color = lInput
        End If
    Next rCell
    Application.ScreenUpdating = True
    Exit Sub
Failed:
    Application.ScreenUpdating = True
    ReportError "autocolor the selection"
End Sub

' A formula with the text in "quotes" removed, so ="Q1!" isn't mistaken for a link.
Private Function WithoutText(ByVal sFormula As String) As String
    Dim i As Long, ch As String, bInText As Boolean, sOut As String
    For i = 1 To Len(sFormula)
        ch = Mid$(sFormula, i, 1)
        If ch = """" Then
            bInText = Not bInText
        ElseIf Not bInText Then
            sOut = sOut & ch
        End If
    Next i
    WithoutText = sOut
End Function

' ---------------------------------------------------------------------------
' Borders and alignment
' ---------------------------------------------------------------------------
' Outer borders: bottom -> top and bottom -> outline -> none
Public Sub BorderCycle()
    Dim bTop As Boolean, bBottom As Boolean, bLeft As Boolean, bRight As Boolean
    Dim iNext As Long

    If TypeName(Selection) <> "Range" Then Exit Sub
    On Error GoTo Failed
    bTop = HasEdge(Selection.Borders(xlEdgeTop))
    bBottom = HasEdge(Selection.Borders(xlEdgeBottom))
    bLeft = HasEdge(Selection.Borders(xlEdgeLeft))
    bRight = HasEdge(Selection.Borders(xlEdgeRight))

    If bTop And bBottom And bLeft And bRight Then
        iNext = 3                   ' outline -> none
    ElseIf bTop And bBottom Then
        iNext = 2                   ' top and bottom -> outline
    ElseIf bBottom Then
        iNext = 1                   ' bottom -> top and bottom
    Else
        iNext = 0                   ' anything else -> bottom
    End If

    SetEdge xlEdgeTop, (iNext = 1 Or iNext = 2)
    SetEdge xlEdgeBottom, (iNext <= 2)
    SetEdge xlEdgeLeft, (iNext = 2)
    SetEdge xlEdgeRight, (iNext = 2)
    Exit Sub
Failed:
    ReportError "change the borders"
End Sub

' Toggle one outer edge of the selection: add a thin border if that edge has none,
' remove it if it has one. A selection where the edge is mixed gets a border.
Public Sub BorderTopToggle()
    ToggleEdge xlEdgeTop
End Sub

Public Sub BorderBottomToggle()
    ToggleEdge xlEdgeBottom
End Sub

Public Sub BorderLeftToggle()
    ToggleEdge xlEdgeLeft
End Sub

Public Sub BorderRightToggle()
    ToggleEdge xlEdgeRight
End Sub

Private Sub ToggleEdge(ByVal iEdge As XlBordersIndex)
    If TypeName(Selection) <> "Range" Then Exit Sub
    On Error GoTo Failed
    SetEdge iEdge, Not HasEdge(Selection.Borders(iEdge))
    Exit Sub
Failed:
    ReportError "change the border"
End Sub

Private Function HasEdge(ByVal oBorder As Border) As Boolean
    Dim vStyle As Variant
    vStyle = oBorder.LineStyle
    If IsNull(vStyle) Then Exit Function        ' mixed across the selection
    HasEdge = (vStyle <> xlNone)
End Function

Private Sub SetEdge(ByVal iEdge As XlBordersIndex, ByVal bOn As Boolean)
    With Selection.Borders(iEdge)
        If bOn Then
            .LineStyle = xlContinuous
            .Weight = xlThin
        Else
            .LineStyle = xlNone
        End If
    End With
End Sub

' Center across selection -> left -> center -> right -> general
Public Sub AlignCycle()
    Dim vList As Variant, vCurrent As Variant, i As Long, iNext As Long

    If TypeName(Selection) <> "Range" Then Exit Sub
    vList = Array(xlCenterAcrossSelection, xlLeft, xlCenter, xlRight, xlGeneral)

    On Error GoTo Failed
    vCurrent = ActiveCell.HorizontalAlignment
    iNext = 0
    For i = 0 To UBound(vList)
        If vCurrent = vList(i) Then iNext = (i + 1) Mod (UBound(vList) + 1): Exit For
    Next i
    Selection.HorizontalAlignment = vList(iNext)
    Exit Sub
Failed:
    ReportError "change the alignment"
End Sub
