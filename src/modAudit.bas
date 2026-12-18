Attribute VB_Name = "modAudit"
Option Explicit

' Excel Auditor
' Tracer entry points and a few general helpers. The tracer dialog itself is
' dlgAudit; keyboard shortcuts are assigned in modKeys; formatting shortcuts are
' in modFormats; the ribbon is handled by modRibbon.

' ---------------------------------------------------------------------------
' Shared state used by the dlgAudit form
' ---------------------------------------------------------------------------
Public rStart As Range          ' cell selected when the trace started; Esc / Cancel returns here
Public rHome As Range           ' cell currently being traced; updated on every drill-down
Public iDirection As Integer    ' what the dialog traces when it opens: 0 nothing, 1 precedents, 2 dependents

' ---------------------------------------------------------------------------
' Tracer entry points
' ---------------------------------------------------------------------------
' Opens the tracer without tracing anything yet (use its buttons).
Public Sub Audit()
    OpenTracer 0
End Sub

Public Sub TracePrecedents()
    OpenTracer 1
End Sub

Public Sub TraceDependents()
    OpenTracer 2
End Sub

Private Sub OpenTracer(ByVal iDir As Integer)
    Dim frm As Object

    If TypeName(Selection) <> "Range" Then Exit Sub     ' a chart or shape is selected

    ' If the tracer is already open, close it so it starts fresh on the new cell.
    For Each frm In VBA.UserForms
        If TypeName(frm) = "dlgAudit" Then
            Unload frm
            Exit For
        End If
    Next frm

    Set rStart = ActiveCell
    Set rHome = ActiveCell
    iDirection = iDir
    dlgAudit.sHow vbModeless
End Sub

' ---------------------------------------------------------------------------
' Other helpers
' ---------------------------------------------------------------------------
' Inserts the selected rows 100 times.
Public Sub Insert()
    Dim i As Long
    If TypeName(Selection) <> "Range" Then Exit Sub
    On Error GoTo Failed
    For i = 1 To 100
        Selection.EntireRow.Insert
    Next i
    Exit Sub
Failed:
    MsgBox "Couldn't insert rows: " & Err.Description, vbExclamation, APP_NAME
End Sub

' Collapses outline groups to level 1 on every sheet.
Public Sub Contract()
    ShowOutlineLevel 1
End Sub

' Expands outline groups to level 2 on every sheet.
Public Sub Expand()
    ShowOutlineLevel 2
End Sub

Private Sub ShowOutlineLevel(ByVal iLevel As Integer)
    Dim ws As Worksheet
    For Each ws In ActiveWorkbook.Worksheets
        On Error Resume Next            ' skip sheets that are protected or have no outline
        ws.Outline.ShowLevels RowLevels:=iLevel
        ws.Outline.ShowLevels ColumnLevels:=iLevel
        On Error GoTo 0
    Next ws
End Sub

' Shows the active cell's formula result in a message box.
Public Sub Eval()
    Dim vResult As Variant
    On Error GoTo Failed
    vResult = Evaluate(ActiveCell.Formula)
    If IsArray(vResult) Then
        MsgBox "The formula returns several values (an array).", vbInformation, APP_NAME
    ElseIf IsError(vResult) Then
        MsgBox "The formula returns an error: " & ActiveCell.Text, vbInformation, APP_NAME
    Else
        MsgBox CStr(vResult), vbInformation, APP_NAME
    End If
    Exit Sub
Failed:
    MsgBox "Couldn't evaluate this cell: " & Err.Description, vbExclamation, APP_NAME
End Sub
