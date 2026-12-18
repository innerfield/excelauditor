Attribute VB_Name = "modKeys"
Option Explicit

' Excel Auditor
' Every keyboard shortcut the add-in offers is listed in ActionList. Each one can be
' switched off or moved to another key through saved settings, and the formatting
' cycles read their format and color lists from saved settings too. The settings
' dialog (frmSettings) edits those settings and then calls Overwrite.
'
' Settings are stored per user with SaveSetting/GetSetting (the registry on Windows,
' a preferences file on Mac), so they survive installing a new copy of the add-in.

Public Const APP_NAME As String = "Excel Auditor"

#If Mac Then
    Private Const CTRL_NAME As String = "Control"
    Private Const ALT_NAME As String = "Option"
#Else
    Private Const CTRL_NAME As String = "Ctrl"
    Private Const ALT_NAME As String = "Alt"
#End If

Private mAssigned As Collection     ' keys this add-in has currently taken over

' Array(setting id, macro, default key, description)
' Key syntax is Application.OnKey's: ^ = Ctrl, + = Shift, % = Alt.
' Keys with a special meaning, like [ and ], go in braces: {[} is the [ key.
' An empty default key means no shortcut until one is set in Settings.
' (VBA allows at most 24 continued lines in one statement; this list uses 23.)
Public Function ActionList() As Variant
    ActionList = Array( _
        Array("TracePrecedents", "TracePrecedents", "^+{[}", "Trace precedents"), _
        Array("TraceDependents", "TraceDependents", "^+{]}", "Trace dependents"), _
        Array("TracePrecedents2", "TracePrecedents", "^{[}", "Trace precedents (second key)"), _
        Array("TraceDependents2", "TraceDependents", "^{]}", "Trace dependents (second key)"), _
        Array("IncreaseDecimal", "IncreaseDecimal", "^.", "Increase decimals"), _
        Array("DecreaseDecimal", "DecreaseDecimal", "^,", "Decrease decimals"), _
        Array("BlueBlackCycle", "BlueBlackCycle", "^;", "Font color: black / blue"), _
        Array("ColorCycle", "ColorCycle", "^+:", "Font color cycle"), _
        Array("AutoColor", "AutoColor", "^%.", "Autocolor inputs, formulas and links"), _
        Array("NumberCycle", "NumberCycle", "^+1", "Number format cycle"), _
        Array("PercentCycle", "PercentCycle", "^+5", "Percent format cycle"), _
        Array("MultipleCycle", "MultipleCycle", "^+x", "Multiple (0.0x) format cycle"), _
        Array("YearCycle", "YearCycle", "^+y", "Year format cycle (A / E)"), _
        Array("FillCycle", "FillCycle", "^+k", "Fill color cycle"), _
        Array("BorderCycle", "BorderCycle", "^+b", "Border cycle"), _
        Array("BorderTop", "BorderTopToggle", "^%+{UP}", "Top border on/off"), _
        Array("BorderBottom", "BorderBottomToggle", "^%+{DOWN}", "Bottom border on/off"), _
        Array("BorderLeft", "BorderLeftToggle", "^%+{LEFT}", "Left border on/off"), _
        Array("BorderRight", "BorderRightToggle", "^%+{RIGHT}", "Right border on/off"), _
        Array("AlignCycle", "AlignCycle", "^+h", "Horizontal alignment cycle"), _
        Array("CollapseGroups", "Contract", "", "Collapse grouped rows/columns on every sheet"), _
        Array("ExpandGroups", "Expand", "", "Expand grouped rows/columns on every sheet"), _
        Array("Settings", "ShowSettings", "^%+s", "Open Settings"))
End Function

' The ActionList entry with this setting id, or Empty if there isn't one.
Public Function FindAction(ByVal sId As String) As Variant
    Dim vAction As Variant
    For Each vAction In ActionList()
        If CStr(vAction(0)) = sId Then
            FindAction = vAction
            Exit Function
        End If
    Next vAction
End Function

' ---------------------------------------------------------------------------
' Saved settings
' ---------------------------------------------------------------------------
Public Function ShortcutKey(ByVal sId As String, ByVal sDefault As String) As String
    ShortcutKey = GetSetting(APP_NAME, "Keys", sId, sDefault)
End Function

Public Function ShortcutEnabled(ByVal sId As String) As Boolean
    ShortcutEnabled = (GetSetting(APP_NAME, "Enabled", sId, "1") = "1")
End Function

' Format and color lists are stored as one string with | between items.
Public Function ListSetting(ByVal sId As String, ByVal sDefault As String) As Variant
    ListSetting = Split(GetSetting(APP_NAME, "Lists", sId, sDefault), "|")
End Function

' Saves one shortcut. Values equal to the default are removed rather than saved,
' so a future version's new default still applies to people who never changed it.
Public Sub SaveShortcut(ByVal sId As String, ByVal sDefault As String, _
                        ByVal sKey As String, ByVal bOn As Boolean)
    On Error Resume Next            ' DeleteSetting errors if the value was never saved
    If sKey = sDefault Then
        DeleteSetting APP_NAME, "Keys", sId
    Else
        SaveSetting APP_NAME, "Keys", sId, sKey
    End If
    If bOn Then
        DeleteSetting APP_NAME, "Enabled", sId
    Else
        SaveSetting APP_NAME, "Enabled", sId, "0"
    End If
    On Error GoTo 0
End Sub

Public Sub SaveList(ByVal sId As String, ByVal sDefault As String, ByVal sValue As String)
    On Error Resume Next
    If sValue = sDefault Then
        DeleteSetting APP_NAME, "Lists", sId
    Else
        SaveSetting APP_NAME, "Lists", sId, sValue
    End If
    On Error GoTo 0
End Sub

' Puts every shortcut, format and color back to the defaults in this code.
Public Sub ResetAllSettings()
    RestoreKeys
    On Error Resume Next            ' DeleteSetting errors if nothing has been saved yet
    DeleteSetting APP_NAME
    On Error GoTo 0
    Overwrite
End Sub

' ---------------------------------------------------------------------------
' Assigning and releasing keys
' ---------------------------------------------------------------------------
' Takes over every enabled shortcut. Safe to call again after settings change.
Public Sub Overwrite()
    Dim vAction As Variant, sKey As String

    RestoreKeys                     ' release the previous set first
    Set mAssigned = New Collection

    For Each vAction In ActionList()
        If ShortcutEnabled(CStr(vAction(0))) Then
            sKey = ShortcutKey(CStr(vAction(0)), CStr(vAction(2)))
            If Len(sKey) > 0 Then
                ' Qualify the macro with this file's name so the right one runs even if
                ' another open workbook has a macro with the same name.
                On Error Resume Next    ' a bad key in the settings shouldn't stop the rest
                Application.OnKey sKey, "'" & ThisWorkbook.Name & "'!" & CStr(vAction(1))
                If Err.Number = 0 Then mAssigned.Add sKey
                On Error GoTo 0
            End If
        End If
    Next vAction
End Sub

' Gives every key this add-in took over back to Excel.
Public Sub RestoreKeys()
    Dim vKey As Variant, vAction As Variant, sKey As String

    On Error Resume Next
    If mAssigned Is Nothing Then
        ' Lost track (for example the VBA project was reset): release the keys in the current settings.
        For Each vAction In ActionList()
            sKey = ShortcutKey(CStr(vAction(0)), CStr(vAction(2)))
            If Len(sKey) > 0 Then Application.OnKey sKey
        Next vAction
    Else
        For Each vKey In mAssigned
            Application.OnKey CStr(vKey)
        Next vKey
        Set mAssigned = Nothing
    End If
    On Error GoTo 0
End Sub

' ---------------------------------------------------------------------------
' Showing and recording keys (used by the settings dialog and ribbon tips)
' ---------------------------------------------------------------------------
' "^%+{UP}" -> "Ctrl+Alt+Shift+Up"; "^+{[}" -> "Ctrl+Shift+["; "" -> "(none)"
Public Function KeyToText(ByVal sKey As String) As String
    Dim i As Long, ch As String, sMods As String, sRest As String

    If Len(sKey) = 0 Then
        KeyToText = "(none)"
        Exit Function
    End If

    i = 1
    Do While i < Len(sKey)                      ' the last character is always the key itself
        ch = Mid$(sKey, i, 1)
        If ch = "^" Then
            sMods = sMods & CTRL_NAME & "+"
        ElseIf ch = "%" Then
            sMods = sMods & ALT_NAME & "+"
        ElseIf ch = "+" Then
            sMods = sMods & "Shift+"
        Else
            Exit Do
        End If
        i = i + 1
    Loop

    sRest = Mid$(sKey, i)
    If Len(sRest) > 2 And Left$(sRest, 1) = "{" And Right$(sRest, 1) = "}" Then
        sRest = Mid$(sRest, 2, Len(sRest) - 2)
    End If
    Select Case UCase$(sRest)
        Case "UP": sRest = "Up"
        Case "DOWN": sRest = "Down"
        Case "LEFT": sRest = "Left"
        Case "RIGHT": sRest = "Right"
        Case "PGUP": sRest = "Page Up"
        Case "PGDN": sRest = "Page Down"
        Case "HOME": sRest = "Home"
        Case "END": sRest = "End"
        Case "INSERT": sRest = "Insert"
        Case "DELETE": sRest = "Delete"
        Case Else
            If Len(sRest) = 1 Then sRest = UCase$(sRest)
    End Select
    KeyToText = sMods & sRest
End Function

' Turns a keypress in a form (KeyDown's KeyCode and Shift) into an OnKey string.
' Returns "" unless Ctrl and/or Alt is held with a key a shortcut can use.
Public Function KeyFromPress(ByVal lKeyCode As Long, ByVal iShift As Integer) As String
    Dim sKey As String, sMods As String

    Select Case lKeyCode
        Case 65 To 90: sKey = LCase$(Chr$(lKeyCode))        ' A-Z
        Case 48 To 57: sKey = Chr$(lKeyCode)                ' 0-9
        Case 37: sKey = "{LEFT}"
        Case 38: sKey = "{UP}"
        Case 39: sKey = "{RIGHT}"
        Case 40: sKey = "{DOWN}"
        Case 33: sKey = "{PGUP}"
        Case 34: sKey = "{PGDN}"
        Case 35: sKey = "{END}"
        Case 36: sKey = "{HOME}"
        Case 45: sKey = "{INSERT}"
        Case 46: sKey = "{DELETE}"
        Case 112 To 123: sKey = "{F" & (lKeyCode - 111) & "}"
        Case 186: sKey = ";"
        Case 187: sKey = "="
        Case 188: sKey = ","
        Case 189: sKey = "-"
        Case 190: sKey = "."
        Case 191: sKey = "/"
        Case 192: sKey = "`"
        Case 219: sKey = "{[}"
        Case 220: sKey = "\"
        Case 221: sKey = "{]}"
        Case 222: sKey = "'"
        Case Else: Exit Function
    End Select

    If (iShift And 2) = 0 And (iShift And 4) = 0 Then Exit Function    ' needs Ctrl or Alt
    If (iShift And 2) <> 0 Then sMods = sMods & "^"
    If (iShift And 4) <> 0 Then sMods = sMods & "%"
    If (iShift And 1) <> 0 Then sMods = sMods & "+"
    KeyFromPress = sMods & sKey
End Function

' What Excel itself uses a key for, if it's one people are likely to miss.
Public Function ExcelShortcutName(ByVal sKey As String) As String
    Dim s As String
    Select Case LCase$(sKey)
        Case "^a": s = "Select all"
        Case "^b": s = "Bold"
        Case "^c": s = "Copy"
        Case "^d": s = "Fill down"
        Case "^f": s = "Find"
        Case "^g": s = "Go To"
        Case "^h": s = "Replace"
        Case "^i": s = "Italic"
        Case "^k": s = "Insert link"
        Case "^n": s = "New workbook"
        Case "^o": s = "Open"
        Case "^p": s = "Print"
        Case "^r": s = "Fill right"
        Case "^s": s = "Save"
        Case "^t": s = "Create table"
        Case "^u": s = "Underline"
        Case "^v": s = "Paste"
        Case "^w": s = "Close window"
        Case "^x": s = "Cut"
        Case "^y": s = "Redo"
        Case "^z": s = "Undo"
        Case "^1": s = "Format Cells"
        Case "^;": s = "Insert today's date"
        Case "^+:", "^+;": s = "Insert the current time"
        Case "^.": s = "Move to the next corner of the selection"
        Case "^{[}": s = "Select direct precedents"
        Case "^{]}": s = "Select direct dependents"
        Case "^+{[}": s = "Select all precedents"
        Case "^+{]}": s = "Select all dependents"
        Case "^+1": s = "Number format with 2 decimals"
        Case "^+4": s = "Currency format"
        Case "^+5": s = "Percent format"
        Case "^{up}", "^{down}", "^{left}", "^{right}": s = "Move to the edge of the data"
        Case "^+{up}", "^+{down}", "^+{left}", "^+{right}": s = "Select to the edge of the data"
        Case "^{home}": s = "Go to cell A1"
        Case "^{end}": s = "Go to the last used cell"
        Case "^{pgup}", "^{pgdn}": s = "Switch sheets"
    End Select
    ExcelShortcutName = s
End Function
