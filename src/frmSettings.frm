Attribute VB_Name = "frmSettings"
Attribute VB_Base = "0{7ACB7E53-86E5-6746-B130-8F8FE31C5519}{6F4AC9A4-41E9-9043-A635-EAF8DE6BA964}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

' Excel Auditor
' Settings dialog: shortcut keys and on/off switches, the number format lists and
' the color lists used by the formatting shortcuts.
' Changes are kept in this dialog until you click Save. Save writes them to the
' saved settings (modKeys.SaveShortcut / SaveList), re-assigns the shortcuts,
' and refreshes the ribbon tooltips. Cancel or Esc discards them.

Private Const COLOR_ROWS As Long = 6

Private mvActions As Variant        ' modKeys.ActionList()
Private msKey() As String           ' working copy of each shortcut's key
Private mbOn() As Boolean           ' working copy of each shortcut's on/off
Private mvLists As Variant          ' modFormats.ListCatalog()
Private msList() As String          ' working copy of each list, | between items
Private mlFormatIdx() As Long       ' catalog position of each line in lstFormatLists
Private mlColorIdx() As Long        ' catalog position of each line in lstColorLists
Private mbLoading As Boolean        ' filling controls from code: ignore their change events

' ---------------------------------------------------------------------------
' Opening
' ---------------------------------------------------------------------------
Private Sub UserForm_Initialize()
    mvActions = ActionList()
    mvLists = ListCatalog()
    LoadWorkingCopies
    FillLists
    mpTabs.Value = 0
End Sub

' Reads the current saved settings into this dialog's working copies.
Private Sub LoadWorkingCopies()
    Dim i As Long

    ReDim msKey(0 To UBound(mvActions))
    ReDim mbOn(0 To UBound(mvActions))
    For i = 0 To UBound(mvActions)
        msKey(i) = ShortcutKey(CStr(mvActions(i)(0)), CStr(mvActions(i)(2)))
        mbOn(i) = ShortcutEnabled(CStr(mvActions(i)(0)))
    Next i

    ReDim msList(0 To UBound(mvLists))
    For i = 0 To UBound(mvLists)
        msList(i) = GetSetting(APP_NAME, "Lists", CStr(mvLists(i)(0)), CStr(mvLists(i)(3)))
    Next i
End Sub

Private Sub FillLists()
    Dim i As Long, n As Long

    mbLoading = True
    lstKeys.Clear
    For i = 0 To UBound(mvActions)
        lstKeys.AddItem CStr(mvActions(i)(3))
        RefreshKeyRow i
    Next i

    lstFormatLists.Clear
    lstColorLists.Clear
    For i = 0 To UBound(mvLists)
        If CStr(mvLists(i)(2)) = "format" Then
            n = lstFormatLists.ListCount
            ReDim Preserve mlFormatIdx(0 To n)
            mlFormatIdx(n) = i
            lstFormatLists.AddItem CStr(mvLists(i)(1))
        Else
            n = lstColorLists.ListCount
            ReDim Preserve mlColorIdx(0 To n)
            mlColorIdx(n) = i
            lstColorLists.AddItem CStr(mvLists(i)(1))
        End If
    Next i
    mbLoading = False

    lstKeys.ListIndex = 0                   ' each fires its _Change, which fills the details
    lstFormatLists.ListIndex = 0
    lstColorLists.ListIndex = 0
End Sub

' ---------------------------------------------------------------------------
' Shortcuts tab
' ---------------------------------------------------------------------------
Private Sub lstKeys_Change()
    Dim i As Long
    i = lstKeys.ListIndex
    If mbLoading Or i < 0 Then Exit Sub
    mbLoading = True
    chkKeyOn.Value = mbOn(i)
    txtKey.Text = KeyToText(msKey(i))
    mbLoading = False
    ShowKeyWarning i
End Sub

Private Sub chkKeyOn_Click()
    Dim i As Long
    i = lstKeys.ListIndex
    If mbLoading Or i < 0 Then Exit Sub
    mbOn(i) = chkKeyOn.Value
    RefreshKeyRow i
    ShowKeyWarning i
End Sub

' Records the key combination pressed while the Key box has focus.
Private Sub txtKey_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Dim i As Long, sKey As String

    i = lstKeys.ListIndex
    If i < 0 Then Exit Sub
    Select Case KeyCode
        Case vbKeyTab, vbKeyEscape
            Exit Sub                        ' let these move focus / close the dialog
        Case vbKeyShift, vbKeyControl, vbKeyMenu
            Exit Sub                        ' a modifier on its own: wait for the actual key
    End Select

    sKey = KeyFromPress(CLng(KeyCode), Shift)
    KeyCode = 0                             ' don't let the keypress do anything else
    If Len(sKey) = 0 Then
        lblKeyWarn.Caption = "Hold Ctrl and/or Alt (plus Shift if you like) and press a letter, " & _
                             "number, arrow, F-key or punctuation key."
        Exit Sub
    End If

    msKey(i) = sKey
    mbOn(i) = True
    mbLoading = True
    chkKeyOn.Value = True
    txtKey.Text = KeyToText(sKey)
    mbLoading = False
    RefreshKeyRow i
    ShowKeyWarning i
End Sub

Private Sub btnKeyDefault_Click()
    Dim i As Long
    i = lstKeys.ListIndex
    If i < 0 Then Exit Sub
    msKey(i) = CStr(mvActions(i)(2))
    mbOn(i) = True
    lstKeys_Change
    RefreshKeyRow i
End Sub

Private Sub RefreshKeyRow(ByVal i As Long)
    lstKeys.List(i, 1) = KeyToText(msKey(i))
    If Len(msKey(i)) = 0 Then
        lstKeys.List(i, 2) = "-"
    Else
        lstKeys.List(i, 2) = IIf(mbOn(i), "On", "Off")
    End If
End Sub

' Warns when the key is also used by another shortcut here, or by Excel itself.
Private Sub ShowKeyWarning(ByVal i As Long)
    Dim j As Long, s As String, sExcel As String

    If Not mbOn(i) Or Len(msKey(i)) = 0 Then
        lblKeyWarn.Caption = ""
        Exit Sub
    End If
    For j = 0 To UBound(mvActions)
        If j <> i And mbOn(j) And LCase$(msKey(j)) = LCase$(msKey(i)) Then
            s = s & "Also assigned to: " & CStr(mvActions(j)(3)) & ". "
        End If
    Next j
    sExcel = ExcelShortcutName(msKey(i))
    If Len(sExcel) > 0 Then
        s = s & "While the add-in is loaded, this replaces Excel's own " & KeyToText(msKey(i)) & _
            " (" & sExcel & ")."
    End If
    lblKeyWarn.Caption = s
End Sub

' ---------------------------------------------------------------------------
' Number formats tab
' ---------------------------------------------------------------------------
Private Function CurrentFormatList() As Long
    If lstFormatLists.ListIndex < 0 Then
        CurrentFormatList = -1
    Else
        CurrentFormatList = mlFormatIdx(lstFormatLists.ListIndex)
    End If
End Function

Private Sub lstFormatLists_Change()
    Dim j As Long
    j = CurrentFormatList()
    If mbLoading Or j < 0 Then Exit Sub
    mbLoading = True
    txtFormats.Text = Join(Split(msList(j), "|"), vbCrLf)
    mbLoading = False
    ShowPreview j
End Sub

Private Sub txtFormats_Change()
    Dim j As Long, vLine As Variant, s As String
    j = CurrentFormatList()
    If mbLoading Or j < 0 Then Exit Sub
    For Each vLine In Split(Replace(txtFormats.Text, vbCr, ""), vbLf)
        If Len(Trim$(CStr(vLine))) > 0 Then
            s = s & IIf(Len(s) > 0, "|", "") & CStr(vLine)
        End If
    Next vLine
    msList(j) = s
    ShowPreview j
End Sub

Private Sub btnFormatsDefault_Click()
    Dim j As Long
    j = CurrentFormatList()
    If j < 0 Then Exit Sub
    msList(j) = CStr(mvLists(j)(3))
    lstFormatLists_Change
End Sub

' Shows each format applied to the list's sample numbers.
Private Sub ShowPreview(ByVal j As Long)
    Dim vFormats As Variant, vSamples As Variant, i As Long, k As Long
    Dim sLine As String, sOut As String

    vFormats = Split(msList(j), "|")
    vSamples = Split(CStr(mvLists(j)(4)), ";")
    For i = 0 To UBound(vFormats)
        sLine = ""
        For k = 0 To UBound(vSamples)
            sLine = sLine & IIf(k > 0, "      ", "") & SampleText(Val(vSamples(k)), CStr(vFormats(i)))
        Next k
        sOut = sOut & (i + 1) & ".   " & sLine & vbLf
    Next i
    If Len(sOut) = 0 Then sOut = "(No formats: the shortcut won't do anything.)"
    lblPreview.Caption = sOut
End Sub

Private Function SampleText(ByVal dValue As Double, ByVal sFormat As String) As String
    On Error GoTo Bad
    SampleText = Application.WorksheetFunction.Text(dValue, sFormat)
    Exit Function
Bad:
    SampleText = "(Excel doesn't accept this format)"
End Function

' ---------------------------------------------------------------------------
' Colors tab
' ---------------------------------------------------------------------------
Private Function CurrentColorList() As Long
    If lstColorLists.ListIndex < 0 Then
        CurrentColorList = -1
    Else
        CurrentColorList = mlColorIdx(lstColorLists.ListIndex)
    End If
End Function

' Number of color rows the current list has: fixed if it has row names, else all 6.
Private Function ColorRowCount(ByVal j As Long) As Long
    If Len(CStr(mvLists(j)(5))) > 0 Then
        ColorRowCount = UBound(Split(CStr(mvLists(j)(5)), "|")) + 1
    Else
        ColorRowCount = COLOR_ROWS
    End If
End Function

Private Sub lstColorLists_Change()
    Dim j As Long, k As Long, vColors As Variant, vNames As Variant, bFixed As Boolean

    j = CurrentColorList()
    If mbLoading Or j < 0 Then Exit Sub
    vColors = Split(msList(j), "|")
    bFixed = (Len(CStr(mvLists(j)(5))) > 0)
    If bFixed Then vNames = Split(CStr(mvLists(j)(5)), "|")

    mbLoading = True
    For k = 0 To COLOR_ROWS - 1
        If k < ColorRowCount(j) Then
            Me.Controls("lblRow" & k).Visible = True
            Me.Controls("lblSw" & k).Visible = True
            Me.Controls("txtCol" & k).Visible = True
            If bFixed Then
                Me.Controls("lblRow" & k).Caption = CStr(vNames(k))
            Else
                Me.Controls("lblRow" & k).Caption = "Color " & (k + 1)
            End If
            If k <= UBound(vColors) Then
                Me.Controls("txtCol" & k).Text = ColorToText(CLng(Val(vColors(k))))
            Else
                Me.Controls("txtCol" & k).Text = ""
            End If
        Else
            Me.Controls("lblRow" & k).Visible = False
            Me.Controls("lblSw" & k).Visible = False
            Me.Controls("txtCol" & k).Visible = False
            Me.Controls("txtCol" & k).Text = ""
        End If
        UpdateSwatch k
    Next k
    mbLoading = False
    lblColorWarn.Caption = ""
End Sub

Private Sub btnColorsDefault_Click()
    Dim j As Long
    j = CurrentColorList()
    If j < 0 Then Exit Sub
    msList(j) = CStr(mvLists(j)(3))
    lstColorLists_Change
End Sub

' A color row was edited: update its swatch and the working list.
Private Sub ColorRowChanged(ByVal k As Long)
    If mbLoading Then Exit Sub
    UpdateSwatch k
    RebuildColorList
End Sub

Private Sub UpdateSwatch(ByVal k As Long)
    Dim lColor As Long, oSwatch As Object
    Set oSwatch = Me.Controls("lblSw" & k)
    Select Case ParseColor(Me.Controls("txtCol" & k).Text, lColor)
        Case 1
            If lColor = -1 Then
                oSwatch.BackColor = Me.BackColor
                oSwatch.Caption = "x"           ' no fill
            Else
                oSwatch.BackColor = lColor
                oSwatch.Caption = ""
            End If
        Case 2
            oSwatch.BackColor = Me.BackColor
            oSwatch.Caption = "?"               ' not a valid color
        Case Else
            oSwatch.BackColor = Me.BackColor
            oSwatch.Caption = ""
    End Select
End Sub

' Rebuilds the current list from its rows. A list with a fixed number of colors
' (Autocolor) only changes once every row is valid.
Private Sub RebuildColorList()
    Dim j As Long, k As Long, lColor As Long, s As String, sBad As String

    j = CurrentColorList()
    If j < 0 Then Exit Sub
    For k = 0 To ColorRowCount(j) - 1
        Select Case ParseColor(Me.Controls("txtCol" & k).Text, lColor)
            Case 1
                s = s & IIf(Len(s) > 0, "|", "") & CStr(lColor)
            Case 2
                sBad = sBad & IIf(Len(sBad) > 0, ", ", "") & Me.Controls("lblRow" & k).Caption
            Case Else
                If Len(CStr(mvLists(j)(5))) > 0 Then
                    sBad = sBad & IIf(Len(sBad) > 0, ", ", "") & Me.Controls("lblRow" & k).Caption
                End If
        End Select
    Next k

    If Len(sBad) > 0 Then
        lblColorWarn.Caption = "Not a valid color yet: " & sBad
        If Len(CStr(mvLists(j)(5))) > 0 Then Exit Sub   ' keep the previous colors
    Else
        lblColorWarn.Caption = ""
    End If
    msList(j) = s
End Sub

' 1 = valid color (lColor; -1 means no fill), 2 = not valid, 0 = blank.
Private Function ParseColor(ByVal sText As String, ByRef lColor As Long) As Long
    Dim v As Variant, r As Long, g As Long, b As Long

    sText = LCase$(Trim$(sText))
    If Len(sText) = 0 Then Exit Function
    If sText = "none" Then
        lColor = -1
        ParseColor = 1
        Exit Function
    End If

    On Error GoTo Bad
    If Left$(sText, 1) = "#" And Len(sText) = 7 Then
        r = CLng("&H" & Mid$(sText, 2, 2))
        g = CLng("&H" & Mid$(sText, 4, 2))
        b = CLng("&H" & Mid$(sText, 6, 2))
    Else
        v = Split(sText, ",")
        If UBound(v) <> 2 Then GoTo Bad
        If Not (IsNumeric(v(0)) And IsNumeric(v(1)) And IsNumeric(v(2))) Then GoTo Bad
        r = CLng(v(0)): g = CLng(v(1)): b = CLng(v(2))
    End If
    If r < 0 Or r > 255 Or g < 0 Or g > 255 Or b < 0 Or b > 255 Then GoTo Bad
    lColor = RGB(r, g, b)
    ParseColor = 1
    Exit Function
Bad:
    ParseColor = 2
End Function

Private Function ColorToText(ByVal lColor As Long) As String
    If lColor = -1 Then
        ColorToText = "none"
    Else
        ColorToText = (lColor Mod 256) & ", " & ((lColor \ 256) Mod 256) & ", " & ((lColor \ 65536) Mod 256)
    End If
End Function

' Clicking a swatch opens Excel's color picker (Windows only).
Private Sub PickColor(ByVal k As Long)
#If Mac Then
    MsgBox "On Mac, type the color as red, green, blue, for example 0, 0, 255.", vbInformation, APP_NAME
#Else
    Dim lColor As Long, lOld As Long, r As Long, g As Long, b As Long

    If ParseColor(Me.Controls("txtCol" & k).Text, lColor) <> 1 Or lColor = -1 Then lColor = RGB(255, 255, 255)
    r = lColor Mod 256: g = (lColor \ 256) Mod 256: b = (lColor \ 65536) Mod 256

    ' Excel's picker edits a slot in the workbook's color palette, so borrow slot 1
    ' and put it back afterwards.
    On Error GoTo Done
    lOld = ActiveWorkbook.Colors(1)
    If Application.Dialogs(xlDialogEditColor).sHow(1, r, g, b) Then
        lColor = ActiveWorkbook.Colors(1)
        Me.Controls("txtCol" & k).Text = ColorToText(lColor)     ' fires the row's _Change
    End If
    ActiveWorkbook.Colors(1) = lOld
Done:
#End If
End Sub

' One pair of handlers per color row.
Private Sub txtCol0_Change(): ColorRowChanged 0: End Sub
Private Sub txtCol1_Change(): ColorRowChanged 1: End Sub
Private Sub txtCol2_Change(): ColorRowChanged 2: End Sub
Private Sub txtCol3_Change(): ColorRowChanged 3: End Sub
Private Sub txtCol4_Change(): ColorRowChanged 4: End Sub
Private Sub txtCol5_Change(): ColorRowChanged 5: End Sub

Private Sub lblSw0_Click(): PickColor 0: End Sub
Private Sub lblSw1_Click(): PickColor 1: End Sub
Private Sub lblSw2_Click(): PickColor 2: End Sub
Private Sub lblSw3_Click(): PickColor 3: End Sub
Private Sub lblSw4_Click(): PickColor 4: End Sub
Private Sub lblSw5_Click(): PickColor 5: End Sub

' ---------------------------------------------------------------------------
' Bottom buttons
' ---------------------------------------------------------------------------
Private Sub btnSave_Click()
    Dim i As Long
    For i = 0 To UBound(mvActions)
        SaveShortcut CStr(mvActions(i)(0)), CStr(mvActions(i)(2)), msKey(i), mbOn(i)
    Next i
    For i = 0 To UBound(mvLists)
        SaveList CStr(mvLists(i)(0)), CStr(mvLists(i)(3)), msList(i)
    Next i
    Overwrite                               ' assign the new shortcuts now
    RefreshRibbon                           ' update the ribbon tooltips
    Unload Me
End Sub

Private Sub btnCancel_Click()
    Unload Me
End Sub

Private Sub btnResetAll_Click()
    If MsgBox("Put every shortcut, number format and color back to the defaults?" & vbNewLine & _
              "This takes effect immediately.", vbYesNo + vbQuestion, APP_NAME) <> vbYes Then Exit Sub
    ResetAllSettings
    RefreshRibbon
    LoadWorkingCopies
    FillLists
End Sub
