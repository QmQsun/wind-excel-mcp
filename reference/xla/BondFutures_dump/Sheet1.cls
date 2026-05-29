Attribute VB_Name = "Sheet1"
Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Option Explicit
Private Sub Worksheet_SelectionChange(ByVal yusa As Range)
    If Cells(6, 3) = "5年期当季" Then
        Cells(6, 5).Value = "TF00.CFE"
        Cells(6, 6).Value = "NQ1"
    End If
    
    If Cells(6, 3) = "5年期下季" Then
        Cells(6, 5).Value = "TF01.CFE"
        Cells(6, 6).Value = "NQ2"
    End If
    
    If Cells(6, 3) = "5年期隔季" Then
        Cells(6, 5).Value = "TF02.CFE"
        Cells(6, 6).Value = "NQ3"
    End If
    
    If Cells(6, 3) = "10年期当季" Then
        Cells(6, 5).Value = "T00.CFE"
        Cells(6, 6).Value = "NQ1"
    End If
    
    If Cells(6, 3) = "10年期下季" Then
        Cells(6, 5).Value = "T01.CFE"
        Cells(6, 6).Value = "NQ2"
    End If
    
    If Cells(6, 3) = "10年期隔季" Then
        Cells(6, 5).Value = "T02.CFE"
        Cells(6, 6).Value = "NQ3"
    End If
End Sub
