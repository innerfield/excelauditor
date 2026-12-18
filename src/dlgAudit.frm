Attribute VB_Name = "dlgAudit"
Attribute VB_Base = "0{03996373-BA66-D348-947A-2527D5E5854C}{740799E2-AEF6-684A-A258-C68378D7A296}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

' Excel Auditor
' Tracer dialog: lists the precedents or dependents of a cell in formula order,
' jumps to each one, highlights it in the formula, and lets you drill down.

' Windows calls used to convert screen pixels to points when placing the dialog.
' (Mac screen coordinates are already in points, so it doesn't need them.)
#If Mac Then
#ElseIf VBA7 Then
    Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
    Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hWnd As LongPtr, ByVal hDC As LongPtr) As Long
    Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" (ByVal hDC As LongPtr, ByVal nIndex As Long) As Long
#Else
    Private Declare Function GetDC Lib "user32" (ByVal hWnd As Long) As Long
    Private Declare Function ReleaseDC Lib "user32" (ByVal hWnd As Long, ByVal hDC As Long) As Long
    Private Declare Function GetDeviceCaps Lib "gdi32" (ByVal hDC As Long, ByVal nIndex As Long) As Long
#End If

' One entry per line in lstConnectedCells, in the same order:
' Array(target, highlight start, highlight length). The target is a Range to jump
' to, or (after Indirects) the INDIRECT(...) text to resolve when selected. The
' highlight is where that entry appears in the traced cell's formula (0 = none).
Private mTargets As Collection
Private mbDependents As Boolean     ' the list currently shows dependents
Private mbPlaced As Boolean         ' the dialog has been positioned once
Private mbBatch As Boolean          ' a trace is in progress: GoToItem shouldn't move the dialog yet
Private mbPositioned As Boolean     ' PlaceAwayFrom has actually moved the dialog on screen
Private mlFormulaHl(1 To 2) As Long ' current highlight in txtCurrentFormula: start, length
Private mlCellHl(1 To 2) As Long    ' current highlight in txtCurrentCell: start, length
Private Const OFF_SCREEN As Double = -20000     ' where the dialog waits until it's placed

' ---------------------------------------------------------------------------
' Opening
' ---------------------------------------------------------------------------
Private Sub UserForm_Initialize()
    Set mTargets = New Collection
    Me.StartUpPosition = 0                  ' manual: the dialog positions itself
    ' Formula boxes: wrap long formulas, scroll vertically, keep highlights visible
    ' while the list has focus, and don't let the formula text be edited.
    SetUpFormulaBox txtCurrentFormula
    SetUpFormulaBox txtCurrentCell

    ' Both trace buttons always work; tracing a cell with no formula just reports
    ' "No precedents."
    buttonPrecedents.Enabled = True
    buttonDependents.Enabled = True

    ' Trace and jump to the first entry while the dialog is still loading, so any
    ' switch to another sheet has already happened.
    If iDirection = 1 Then
        TraceAndShowFirst True
    ElseIf iDirection = 2 Then
        TraceAndShowFirst False
    End If

    ' Load the dialog off-screen. It's placed in UserForm_Activate, once Excel has
    ' finished switching sheets, so it only ever appears in its final position.
    Me.Left = OFF_SCREEN
    Me.Top = OFF_SCREEN
End Sub

' Runs when the dialog is shown (and again whenever you click back into it,
' hence mbPlaced). Brings the dialog on screen next to whatever is showing: the
' traced cell if it's on screen, otherwise the precedent the list jumped to.
Private Sub UserForm_Activate()
    If mbPlaced Then Exit Sub
    mbPlaced = True

    DoEvents                                ' let Excel finish redrawing after a sheet switch

    PlaceAwayFrom OpeningAnchor(), False, CurrentSelection()

    ' If the position couldn't be worked out at all, center on Excel's window
    ' rather than leave the dialog off-screen. (Checks a flag rather than Left,
    ' because Excel may adjust a far off-screen position.)
    If Not mbPositioned Then
        Me.Left = Application.Left + (Application.Width - Me.Width) / 2
        Me.Top = Application.Top + (Application.Height - Me.Height) / 2
    End If

    ' Highlights set while the dialog was loading couldn't scroll into view yet.
    HighlightText txtCurrentFormula, mlFormulaHl(1), mlFormulaHl(2)
    HighlightText txtCurrentCell, mlCellHl(1), mlCellHl(2)
    FocusList
End Sub

' ---------------------------------------------------------------------------
' Buttons
' ---------------------------------------------------------------------------
Private Sub buttonPrecedents_Click()
    TraceAndShowFirst True  ' traces from the cell you're on, so this drills down a level
    FocusList
End Sub

Private Sub buttonDependents_Click()
    TraceAndShowFirst False
    FocusList
End Sub

Private Sub buttonIndirects_Click()
    ClearAllArrows
    ResetList
    mbDependents = False
    ListIndirects
    If mTargets.Count = 0 Then
        lstConnectedCells.AddItem "No INDIRECT references."
        lstConnectedCells.Enabled = False
    Else
        SelectFirstItem
    End If
End Sub

Private Sub buttonGoto_Click()
    CloseHere
End Sub

Private Sub buttonCancel_Click()
    CloseAndReturn
End Sub

Private Sub CommandButton4_Click()
    MsgBox "Please contact gil@sitehub.com with bugs/feedback.", vbInformation, APP_NAME
End Sub

' ---------------------------------------------------------------------------
' Keyboard and mouse
'   Enter / double-click / Go To : close and stay on the selected cell
'   Esc / Cancel                 : close and go back to where you started
' ---------------------------------------------------------------------------
Private Sub lstConnectedCells_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        CloseHere
    ElseIf KeyCode = vbKeyEscape Then
        CloseAndReturn
    End If
End Sub

Private Sub buttonGoto_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyEscape Then CloseAndReturn
End Sub

Private Sub UserForm_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyEscape Then CloseAndReturn
End Sub

Private Sub lstConnectedCells_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    CloseHere
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    ClearAllArrows          ' runs on every close, including the window's X button
End Sub

' ---------------------------------------------------------------------------
' The list
' ---------------------------------------------------------------------------
Private Sub lstConnectedCells_Change()
    If lstConnectedCells.ListIndex > -1 Then GoToItem lstConnectedCells.ListIndex
End Sub

Private Sub lstConnectedCells_Enter()
    ' Landing on the list selects the first entry, unless one is already selected.
    If lstConnectedCells.Enabled And lstConnectedCells.ListCount > 0 And lstConnectedCells.ListIndex = -1 Then
        lstConnectedCells.ListIndex = 0         ' fires _Change, which jumps to the cell
    End If
End Sub

Private Sub SelectFirstItem()
    If Not lstConnectedCells.Enabled Then Exit Sub
    If lstConnectedCells.ListCount = 0 Then Exit Sub
    If lstConnectedCells.ListIndex = 0 Then
        GoToItem 0
    Else
        lstConnectedCells.ListIndex = 0         ' fires _Change, which jumps to the cell
    End If
    lstConnectedCells.SetFocus
End Sub

Private Sub FocusList()
    On Error Resume Next
    If lstConnectedCells.Enabled Then lstConnectedCells.SetFocus
    On Error GoTo 0
End Sub

' Traces, then jumps to the first entry, with the screen frozen throughout, so
' Excel redraws once, at the final view, instead of showing the traced sheet
' first and then jumping. If the dialog is already on screen, it's then moved
' once if it covers the traced cell or the selected entry.
Private Sub TraceAndShowFirst(ByVal bPrecedents As Boolean)
    mbBatch = True
    Application.ScreenUpdating = False

    RunTrace bPrecedents
    If lstConnectedCells.Enabled And lstConnectedCells.ListCount > 0 Then
        If lstConnectedCells.ListIndex = 0 Then
            GoToItem 0
        Else
            lstConnectedCells.ListIndex = 0     ' fires _Change, which jumps to the cell
        End If
    End If

    Application.ScreenUpdating = True
    mbBatch = False

    If mbPlaced Then
        DoEvents                                ' let Excel redraw before measuring
        PlaceAwayFrom OpeningAnchor(), True, CurrentSelection()
    End If
End Sub

' The cell the dialog should sit next to: the traced cell if it's on screen,
' otherwise whatever the list jumped to.
Private Function OpeningAnchor() As Range
    Set OpeningAnchor = rHome
    If Not CellIsVisible(rHome) Then Set OpeningAnchor = CurrentSelection()
End Function

Private Function CurrentSelection() As Range
    If TypeName(Selection) = "Range" Then Set CurrentSelection = Selection
End Function

Private Sub ResetList()
    lstConnectedCells.Clear
    lstConnectedCells.Enabled = True            ' a previous "No precedents." may have disabled it
    Set mTargets = New Collection
End Sub

' Jumps to list entry iIndex (0-based), shows that cell's formula, and
' highlights the matching reference.
Private Sub GoToItem(ByVal iIndex As Long)
    Dim vItem As Variant, rTarget As Range, sIndirect As String
    Dim lStart As Long, lLen As Long

    If mTargets Is Nothing Then Exit Sub
    If iIndex < 0 Or iIndex >= mTargets.Count Then Exit Sub
    vItem = mTargets(iIndex + 1)

    ' Precedents and INDIRECTs: highlight this entry in the traced cell's formula.
    HighlightText txtCurrentFormula, CLng(vItem(1)), CLng(vItem(2))

    If IsObject(vItem(0)) Then
        Set rTarget = vItem(0)
    Else
        ' An INDIRECT(...) entry: let Excel work out which range it returns,
        ' evaluated on the traced cell's sheet.
        sIndirect = vItem(0)
        On Error Resume Next
        Set rTarget = rHome.Worksheet.Evaluate(sIndirect)
        On Error GoTo 0
        If rTarget Is Nothing Then
            txtCurrentCell.Value = "(Couldn't work out where " & sIndirect & " points)"
            Exit Sub
        End If
    End If

    On Error Resume Next
    Application.GoTo rTarget, SCROLL:=True
    If Err.Number <> 0 Then
        On Error GoTo 0
        txtCurrentCell.Value = "(Can't go to " & lstConnectedCells.List(iIndex) & ")"
        Exit Sub
    End If
    ActiveWindow.SmallScroll Up:=10, ToLeft:=5  ' show some context above and left of the cell
    On Error GoTo 0

    txtCurrentCell.Value = ActiveCell.Formula
    HighlightText txtCurrentCell, 0, 0

    ' Dependents: highlight where the selected cell's formula refers to the traced cell.
    If mbDependents Then
        LocateInFormula RefTokens(ActiveCell), rHome, lStart, lLen
        HighlightText txtCurrentCell, lStart, lLen
    End If

    ' Move the dialog only if it's covering the cell (or the traced cell, if both are showing).
    If mbPlaced And Not mbBatch Then PlaceAwayFrom rTarget, True, rHome
End Sub

' Selects characters lStart..lStart+lLen-1 of a text box (lStart is 1-based; 0 clears)
' and scrolls them into view.
Private Sub HighlightText(ByVal oBox As MSForms.TextBox, ByVal lStart As Long, ByVal lLen As Long)
    Dim oPrev As Object

    If oBox Is txtCurrentFormula Then
        mlFormulaHl(1) = lStart: mlFormulaHl(2) = lLen
    Else
        mlCellHl(1) = lStart: mlCellHl(2) = lLen
    End If

    On Error Resume Next
    If lStart > 0 And lLen > 0 Then
        If mbPlaced Then
            ' A text box only scrolls to its selection while it has focus, so give it
            ' focus for a moment, then hand focus back. (Before the dialog is showing
            ' this isn't possible; UserForm_Activate re-applies the highlight then.)
            Set oPrev = Me.ActiveControl
            oBox.SetFocus
            oBox.SelStart = lStart - 1 + lLen       ' caret to the end first, then the start,
            oBox.SelStart = lStart - 1              ' so as much of the match as possible shows
            oBox.SelLength = lLen
            If Not oPrev Is Nothing Then
                If Not oPrev Is oBox Then oPrev.SetFocus
            End If
        Else
            oBox.SelStart = lStart - 1
            oBox.SelLength = lLen
        End If
    Else
        oBox.SelLength = 0
    End If
    On Error GoTo 0
End Sub

Private Sub SetUpFormulaBox(ByVal oBox As MSForms.TextBox)
    On Error Resume Next            ' in case a property can't be changed on this platform
    oBox.MultiLine = True
    oBox.WordWrap = True
    oBox.ScrollBars = fmScrollBarsVertical
    oBox.HideSelection = False
    oBox.Locked = True              ' read-only: you can still select and copy
    oBox.TabStop = False
    On Error GoTo 0
End Sub

' ---------------------------------------------------------------------------
' Tracing
' ---------------------------------------------------------------------------
' Fills the list with the direct precedents (or dependents) of the active cell,
' using Excel's own tracer arrows. Precedents are listed in the order they appear
' in the formula; dependents top-to-bottom, this sheet first.
Private Sub RunTrace(ByVal bPrecedents As Boolean)
    Dim rTraced As Range, rLink As Range, colFound As Collection, colTok As Collection
    Dim iArrow As Long, iLink As Long, lErr As Long, i As Long, j As Long, n As Long, lTmp As Long
    Dim bArrowHadLinks As Boolean
    Dim dKey() As Double, lStart() As Long, lLen() As Long, lOrder() As Long

    ClearAllArrows              ' arrows from the previous level, possibly on another sheet
    ResetList
    mbDependents = Not bPrecedents

    Set rTraced = ActiveCell
    Set rHome = rTraced         ' later lookups (INDIRECT, highlights, arrows to clear) use this cell
    txtCurrentFormula.Value = rTraced.Formula
    HighlightText txtCurrentFormula, 0, 0
    Set colFound = New Collection

    On Error GoTo Failed
    If bPrecedents Then rTraced.ShowPrecedents Else rTraced.ShowDependents

    ' Excel numbers each tracer arrow (ArrowNumber). An arrow to another sheet or
    ' workbook carries several references (LinkNumber). Walk every link of every
    ' arrow; NavigateArrow selects whatever that link points at.
    iArrow = 1
    Do
        bArrowHadLinks = False
        iLink = 1
        Do
            Application.GoTo rTraced
            On Error Resume Next
            rTraced.NavigateArrow TowardPrecedent:=bPrecedents, ArrowNumber:=iArrow, LinkNumber:=iLink
            lErr = Err.Number
            On Error GoTo Failed
            If lErr <> 0 Then Exit Do                   ' no such link on this arrow
            If Selection.Address(External:=True) = rTraced.Address(External:=True) Then Exit Do  ' didn't move
            bArrowHadLinks = True
            colFound.Add Selection
            iLink = iLink + 1
        Loop
        If Not bArrowHadLinks Then Exit Do              ' no such arrow: finished
        iArrow = iArrow + 1
    Loop

    Application.GoTo rTraced

    n = colFound.Count
    If n > 0 Then
        ReDim dKey(1 To n): ReDim lStart(1 To n): ReDim lLen(1 To n): ReDim lOrder(1 To n)
        If bPrecedents Then Set colTok = RefTokens(rTraced)

        For i = 1 To n
            Set rLink = colFound(i)
            lOrder(i) = i
            If bPrecedents Then
                ' Where this precedent first appears in the formula. Anything that
                ' can't be found in the text goes at the end, in the order Excel gave it.
                LocateInFormula colTok, rLink, lStart(i), lLen(i)
                If lStart(i) > 0 Then dKey(i) = lStart(i) Else dKey(i) = 1000000# + i
            Else
                dKey(i) = ReadingOrderKey(rTraced, rLink)
            End If
        Next i

        ' Sort by dKey, keeping Excel's order for ties.
        For i = 2 To n
            lTmp = lOrder(i)
            j = i - 1
            Do While j >= 1
                If dKey(lOrder(j)) <= dKey(lTmp) Then Exit Do
                lOrder(j + 1) = lOrder(j)
                j = j - 1
            Loop
            lOrder(j + 1) = lTmp
        Next i

        For i = 1 To n
            Set rLink = colFound(lOrder(i))
            lstConnectedCells.AddItem RefLabel(rTraced, rLink)
            mTargets.Add Array(rLink, lStart(lOrder(i)), lLen(lOrder(i)))
        Next i
    Else
        lstConnectedCells.AddItem IIf(bPrecedents, "No precedents.", "No dependents.")
        lstConnectedCells.Enabled = False
        txtCurrentCell.Value = ""
        On Error Resume Next                            ' SetFocus can fail while the form is loading
        buttonGoto.SetFocus
        On Error GoTo Failed
    End If

    buttonIndirects.Enabled = (InStr(1, LCase$(rTraced.Formula), "indirect(") > 0)
    Me.Caption = n & IIf(bPrecedents, " precedent", " dependent") & IIf(n = 1, "", "s") & _
                 " found for '" & rTraced.Worksheet.Name & "'!" & rTraced.Address
    Exit Sub

Failed:
    lstConnectedCells.AddItem "Couldn't trace this cell: " & Err.Description
    lstConnectedCells.Enabled = False
End Sub

' Sort key for dependents: cells on the traced cell's sheet first, then by row, then column.
Private Function ReadingOrderKey(ByVal rFrom As Range, ByVal rTo As Range) As Double
    If SameSheet(rFrom, rTo) Then ReadingOrderKey = 0 Else ReadingOrderKey = 1000000000000#
    ReadingOrderKey = ReadingOrderKey + rTo.Row * 20000# + rTo.Column
End Function

' How a found range is shown in the list: just the address on the same sheet,
' 'Sheet'!address on another sheet, the full [Book]Sheet!address in another workbook.
Private Function RefLabel(rFrom As Range, rTo As Range) As String
    If rTo.Worksheet.Parent.Name <> rFrom.Worksheet.Parent.Name Then
        RefLabel = rTo.Address(External:=True)
    ElseIf rTo.Worksheet.Name <> rFrom.Worksheet.Name Then
        RefLabel = "'" & rTo.Worksheet.Name & "'!" & rTo.Address
    Else
        RefLabel = rTo.Address
    End If
End Function

' Lists each INDIRECT(...) call in the traced cell's formula.
Private Sub ListIndirects()
    Dim sFormula As String, sLower As String, sCall As String, ch As String
    Dim iStart As Long, i As Long, iDepth As Long, bInText As Boolean

    sFormula = rHome.Formula
    txtCurrentFormula.Value = sFormula
    sLower = LCase$(sFormula)
    iStart = InStr(1, sLower, "indirect(")
    Do While iStart > 0
        ' Find the bracket that closes this INDIRECT( , ignoring brackets inside "text".
        iDepth = 0
        bInText = False
        For i = iStart + Len("indirect") To Len(sFormula)
            ch = Mid$(sFormula, i, 1)
            If ch = """" Then
                bInText = Not bInText
            ElseIf Not bInText Then
                If ch = "(" Then
                    iDepth = iDepth + 1
                ElseIf ch = ")" Then
                    iDepth = iDepth - 1
                    If iDepth = 0 Then Exit For
                End If
            End If
        Next i
        If i > Len(sFormula) Then i = Len(sFormula)

        sCall = Mid$(sFormula, iStart, i - iStart + 1)
        lstConnectedCells.AddItem sCall
        mTargets.Add Array(sCall, iStart, Len(sCall))
        iStart = InStr(i + 1, sLower, "indirect(")
    Loop
End Sub

' ---------------------------------------------------------------------------
' Placing the dialog so it doesn't cover the cell
' ---------------------------------------------------------------------------
' Moves the dialog next to rAnchor without covering it: below, else to the right,
' else above, else to the left, whichever first fits in the visible grid. It also
' keeps clear of rAlso when that's a different cell on screen.
' With bOnlyIfCovering, does nothing unless the dialog currently covers one of them.
Private Sub PlaceAwayFrom(ByVal rAnchor As Range, ByVal bOnlyIfCovering As Boolean, _
                          Optional ByVal rAlso As Range)
    Const GAP As Double = 8
    Dim cL As Double, cT As Double, cR As Double, cB As Double      ' the cell, in screen points
    Dim gL As Double, gT As Double, gR As Double, gB As Double      ' the visible grid
    Dim aL As Double, aT As Double, aR As Double, aB As Double      ' rAlso, if it's showing
    Dim d1 As Double, d2 As Double, d3 As Double, d4 As Double      ' unused grid values for rAlso
    Dim x As Double, y As Double, i As Long, bAlso As Boolean

    If rAnchor Is Nothing Then Exit Sub
    If Not MeasureRange(rAnchor, cL, cT, cR, cB, gL, gT, gR, gB) Then Exit Sub

    If Not rAlso Is Nothing Then
        If rAlso.Address(External:=True) <> rAnchor.Address(External:=True) Then
            If CellIsVisible(rAlso) Then
                bAlso = MeasureRange(rAlso, aL, aT, aR, aB, d1, d2, d3, d4)
            End If
        End If
    End If

    If bOnlyIfCovering Then
        If Not Overlaps(Me.Left, Me.Top, Me.Left + Me.Width, Me.Top + Me.Height, cL, cT, cR, cB) Then
            If Not bAlso Then Exit Sub
            If Not Overlaps(Me.Left, Me.Top, Me.Left + Me.Width, Me.Top + Me.Height, aL, aT, aR, aB) Then Exit Sub
        End If
    End If

    For i = 0 To 3
        Select Case i
            Case 0: x = cL: y = cB + GAP                        ' below
            Case 1: x = cR + GAP: y = cT                        ' right
            Case 2: x = cL: y = cT - GAP - Me.Height            ' above
            Case 3: x = cL - GAP - Me.Width: y = cT             ' left
        End Select
        ' Slide along that side to stay on screen.
        If i = 0 Or i = 2 Then
            x = Clamp(x, gL, gR - Me.Width)
        Else
            y = Clamp(y, gT, gB - Me.Height)
        End If
        If x >= gL And y >= gT And x + Me.Width <= gR And y + Me.Height <= gB Then
            If Not bAlso Then Exit For
            If Not Overlaps(x, y, x + Me.Width, y + Me.Height, aL, aT, aR, aB) Then Exit For
        End If
    Next i

    If i > 3 Then
        ' Nothing fits completely: go below or above, whichever has more room.
        x = Clamp(cL, gL, gR - Me.Width)
        If (gB - cB) >= (cT - gT) Then y = cB + GAP Else y = cT - GAP - Me.Height
    End If
    Me.Left = x
    Me.Top = y
    mbPositioned = True
End Sub

' Screen position of a range and of the visible grid, in points: exact when Excel
' can measure it, otherwise estimated from the size of Excel's window (which is
' what happens on Mac).
Private Function MeasureRange(ByVal r As Range, _
                              ByRef cL As Double, ByRef cT As Double, ByRef cR As Double, ByRef cB As Double, _
                              ByRef gL As Double, ByRef gT As Double, ByRef gR As Double, ByRef gB As Double) As Boolean
    If RangeOnScreen(r, cL, cT, cR, cB) Then
        If GridOnScreen(gL, gT, gR, gB) Then
            MeasureRange = True
            Exit Function
        End If
    End If
    MeasureRange = EstimateOnScreen(r, cL, cT, cR, cB, gL, gT, gR, gB)
End Function

' True if r is on the sheet that's showing and inside what's visible.
' Panes are checked one by one: with frozen rows or columns, the window's own
' VisibleRange only covers the scrolling part. (They're looped by number because
' For Each on Panes fails with error 438.)
Private Function CellIsVisible(ByVal r As Range) As Boolean
    Dim oWin As Object, i As Long
    On Error GoTo Failed
    If r Is Nothing Then Exit Function
    If r.Worksheet.Name <> Application.ActiveSheet.Name Or _
       r.Worksheet.Parent.Name <> Application.ActiveWorkbook.Name Then Exit Function
    Set oWin = Application.ActiveWindow
    For i = 1 To oWin.Panes.Count
        If Not Application.Intersect(oWin.Panes(i).VisibleRange, r.Cells(1, 1)) Is Nothing Then
            CellIsVisible = True
            Exit Function
        End If
    Next i
Failed:
End Function

' Exact screen position of a range, in points, from Excel's own measurement.
Private Function RangeOnScreen(ByVal r As Range, ByRef dL As Double, ByRef dT As Double, _
                               ByRef dR As Double, ByRef dB As Double) As Boolean
    Dim oWin As Object, oPane As Object, i As Long, dPP As Double
    On Error GoTo Failed

    If Not CellIsVisible(r) Then Exit Function
    Set oWin = Application.ActiveWindow
    Set oPane = oWin.ActivePane
    If oWin.Panes.Count > 1 Then                        ' frozen or split: use the pane showing the cell
        For i = 1 To oWin.Panes.Count
            If Not Application.Intersect(oWin.Panes(i).VisibleRange, r.Cells(1, 1)) Is Nothing Then
                Set oPane = oWin.Panes(i)
                Exit For
            End If
        Next i
    End If

    dPP = PointsPerPixel()
    dL = oPane.PointsToScreenPixelsX(CLng(r.Left)) * dPP
    dT = oPane.PointsToScreenPixelsY(CLng(r.Top)) * dPP
    dR = oPane.PointsToScreenPixelsX(CLng(r.Left + r.Width)) * dPP
    dB = oPane.PointsToScreenPixelsY(CLng(r.Top + r.Height)) * dPP
    RangeOnScreen = True
Failed:
End Function

' Exact screen position of the visible part of the grid, in points.
Private Function GridOnScreen(ByRef dL As Double, ByRef dT As Double, _
                              ByRef dR As Double, ByRef dB As Double) As Boolean
    Dim oWin As Object, oFirst As Object, oLast As Object, rFirst As Range, rLast As Range, dPP As Double
    On Error GoTo Failed

    Set oWin = Application.ActiveWindow
    Set oFirst = oWin.Panes(1)
    Set oLast = oWin.Panes(oWin.Panes.Count)
    Set rFirst = oFirst.VisibleRange.Cells(1, 1)
    With oLast.VisibleRange                             ' last fully visible row and column
        Set rLast = .Cells(Application.Max(1, .Rows.Count - 1), Application.Max(1, .Columns.Count - 1))
    End With
    dPP = PointsPerPixel()
    dL = oFirst.PointsToScreenPixelsX(CLng(rFirst.Left)) * dPP
    dT = oFirst.PointsToScreenPixelsY(CLng(rFirst.Top)) * dPP
    dR = oLast.PointsToScreenPixelsX(CLng(rLast.Left + rLast.Width)) * dPP
    dB = oLast.PointsToScreenPixelsY(CLng(rLast.Top + rLast.Height)) * dPP
    GridOnScreen = True
Failed:
End Function

' Estimated screen position of a range and of the grid, worked out from the size
' of Excel's window (Application.Left/Top/Width/Height) and of the sheet area
' inside it (UsableWidth/Height).
Private Function EstimateOnScreen(ByVal r As Range, _
                                  ByRef cL As Double, ByRef cT As Double, ByRef cR As Double, ByRef cB As Double, _
                                  ByRef gL As Double, ByRef gT As Double, ByRef gR As Double, ByRef gB As Double) As Boolean
    Const HEAD_W As Double = 26     ' row number column
    Const HEAD_H As Double = 16     ' column letter row
    Const STATUS_H As Double = 22   ' status bar
    Const SCROLLBAR_W As Double = 16
    Dim oWin As Object, rVis As Range, ws As Worksheet, z As Double
    Dim aL As Double, aT As Double, aW As Double, aH As Double, uW As Double, uH As Double
    Dim xOff As Double, yOff As Double, dFirst As Double
    Dim lSplitRow As Long, lSplitCol As Long
    On Error GoTo Failed

    If Not CellIsVisible(r) Then Exit Function
    Set oWin = Application.ActiveWindow
    Set rVis = oWin.VisibleRange
    z = oWin.Zoom / 100
    aL = Application.Left: aT = Application.Top
    aW = Application.Width: aH = Application.Height
    uW = oWin.UsableWidth: uH = oWin.UsableHeight

    ' The sheet area sits at the bottom of Excel's window, above the status bar.
    gL = aL + (aW - uW) / 2 + HEAD_W
    gR = aL + (aW + uW) / 2 - SCROLLBAR_W
    gT = aT + aH - STATUS_H - uH + HEAD_H
    gB = aT + aH - STATUS_H - SCROLLBAR_W

    ' Distance of the cell from the top-left of the visible grid, in sheet points.
    Set ws = r.Worksheet
    If oWin.FreezePanes Then
        ' Frozen rows/columns are always shown first, then the scrolling part,
        ' which starts at ScrollRow/ScrollColumn.
        lSplitRow = oWin.SplitRow
        lSplitCol = oWin.SplitColumn
        If lSplitRow > 0 Then
            dFirst = ws.Rows(oWin.Panes(1).ScrollRow).Top
            If r.Row <= lSplitRow Then
                yOff = r.Top - dFirst
            Else
                yOff = (ws.Rows(lSplitRow + 1).Top - dFirst) + (r.Top - ws.Rows(oWin.ScrollRow).Top)
            End If
        Else
            yOff = r.Top - ws.Rows(oWin.ScrollRow).Top
        End If
        If lSplitCol > 0 Then
            dFirst = ws.Columns(oWin.Panes(1).ScrollColumn).Left
            If r.Column <= lSplitCol Then
                xOff = r.Left - dFirst
            Else
                xOff = (ws.Columns(lSplitCol + 1).Left - dFirst) + (r.Left - ws.Columns(oWin.ScrollColumn).Left)
            End If
        Else
            xOff = r.Left - ws.Columns(oWin.ScrollColumn).Left
        End If
    Else
        xOff = r.Left - rVis.Left
        yOff = r.Top - rVis.Top
    End If

    cL = gL + xOff * z
    cT = gT + yOff * z
    cR = cL + r.Width * z
    cB = cT + r.Height * z
    EstimateOnScreen = True
Failed:
End Function

Private Function PointsPerPixel() As Double
#If Mac Then
    PointsPerPixel = 1          ' Mac screen coordinates are in points already
#Else
    #If VBA7 Then
        Dim hDC As LongPtr
    #Else
        Dim hDC As Long
    #End If
    hDC = GetDC(0)
    PointsPerPixel = 72 / GetDeviceCaps(hDC, 88)        ' 88 = LOGPIXELSX (usually 96 dpi)
    ReleaseDC 0, hDC
#End If
End Function

Private Function Overlaps(ByVal aL As Double, ByVal aT As Double, ByVal aR As Double, ByVal aB As Double, _
                          ByVal bL As Double, ByVal bT As Double, ByVal bR As Double, ByVal bB As Double) As Boolean
    Overlaps = (aL < bR) And (bL < aR) And (aT < bB) And (bT < aB)
End Function

Private Function Clamp(ByVal v As Double, ByVal lo As Double, ByVal hi As Double) As Double
    If v > hi Then v = hi
    If v < lo Then v = lo
    Clamp = v
End Function

' ---------------------------------------------------------------------------
' Closing
' ---------------------------------------------------------------------------
Private Sub CloseHere()
    Unload Me                   ' QueryClose clears the arrows
End Sub

Private Sub CloseAndReturn()
    On Error Resume Next        ' the starting workbook may have been closed
    If Not rStart Is Nothing Then Application.GoTo rStart
    On Error GoTo 0
    Unload Me
End Sub

Private Sub ClearAllArrows()
    On Error Resume Next        ' a sheet may be protected or its workbook closed
    If Not rHome Is Nothing Then rHome.Worksheet.ClearArrows
    ActiveSheet.ClearArrows
    On Error GoTo 0
End Sub
