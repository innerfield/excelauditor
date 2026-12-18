Attribute VB_Name = "modRibbon"
Option Explicit

' Excel Auditor
' Callbacks for the Auditor ribbon tab and the Auditor group on the Formulas tab
' (customUI/customUI14.xml inside the add-in file). Each button's tag is a setting
' id from modKeys.ActionList, so a button runs the same macro as its shortcut, and
' its tooltip shows the shortcut currently assigned.

Private mRibbon As IRibbonUI

Public Sub Ribbon_Load(ribbon As IRibbonUI)
    Set mRibbon = ribbon
End Sub

' Re-reads the tooltips, e.g. after shortcuts are changed in Settings.
Public Sub RefreshRibbon()
    On Error Resume Next            ' the ribbon reference is lost if the VBA project was reset
    If Not mRibbon Is Nothing Then mRibbon.Invalidate
    On Error GoTo 0
End Sub

Public Sub Ribbon_Action(control As IRibbonControl)
    Dim vAction As Variant
    vAction = FindAction(control.Tag)
    If IsEmpty(vAction) Then Exit Sub
    On Error GoTo Failed
    Application.Run "'" & ThisWorkbook.Name & "'!" & CStr(vAction(1))
    Exit Sub
Failed:
    MsgBox "Couldn't run " & CStr(vAction(3)) & ": " & Err.Description, vbExclamation, APP_NAME
End Sub

' Tooltip: what the button does, plus every shortcut that runs the same macro.
Public Sub Ribbon_Supertip(control As IRibbonControl, ByRef returnedVal)
    Dim vAction As Variant, vOther As Variant, sKeys As String, sKey As String

    vAction = FindAction(control.Tag)
    If IsEmpty(vAction) Then Exit Sub

    For Each vOther In ActionList()
        If CStr(vOther(1)) = CStr(vAction(1)) And ShortcutEnabled(CStr(vOther(0))) Then
            sKey = ShortcutKey(CStr(vOther(0)), CStr(vOther(2)))
            If Len(sKey) > 0 Then sKeys = sKeys & IIf(Len(sKeys) > 0, " or ", "") & KeyToText(sKey)
        End If
    Next vOther

    If Len(sKeys) = 0 Then sKeys = "none (you can set one in Settings)"
    returnedVal = CStr(vAction(3)) & "." & vbLf & "Shortcut: " & sKeys
End Sub

' Opens the settings dialog.
Public Sub ShowSettings()
    frmSettings.sHow
End Sub
