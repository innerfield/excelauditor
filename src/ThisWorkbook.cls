Attribute VB_Name = "ThisWorkbook"
Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Option Explicit

' Excel Auditor
' Assigns the add-in's keyboard shortcuts when it loads and gives the keys back to
' Excel when it closes or is unticked in the Add-ins list.

Private Sub Workbook_Open()
    Overwrite
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    RestoreKeys
End Sub

Private Sub Workbook_AddinUninstall()
    RestoreKeys
End Sub
