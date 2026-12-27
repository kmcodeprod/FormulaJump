VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsAppEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public WithEvents App As Application        ' always on: only double-clicks
Public WithEvents Moves As Application      ' on only while the Return button shows, so it never slows normal work

Private Sub App_SheetBeforeDoubleClick(ByVal Sh As Object, ByVal Target As Range, Cancel As Boolean)
    If Cancel Then Exit Sub                ' the workbook already handles this double-click
    If FJ_HandleDoubleClick(Target.Cells(1, 1)) Then Cancel = True
End Sub

' The Return button belongs to the cell just jumped to, so it goes when the user moves on.
Private Sub Moves_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    FJ_HideReturn
End Sub

Private Sub Moves_SheetActivate(ByVal Sh As Object)
    FJ_HideReturn
End Sub

Private Sub Moves_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    FJ_HideReturn
End Sub

Private Sub Moves_WindowDeactivate(ByVal Wb As Workbook, ByVal Wn As Window)
    FJ_HideReturn
End Sub

Private Sub Moves_WindowResize(ByVal Wb As Workbook, ByVal Wn As Window)
    FJ_HideReturn
End Sub

Private Sub Moves_WorkbookBeforeClose(ByVal Wb As Workbook, Cancel As Boolean)
    FJ_HideReturn
End Sub
