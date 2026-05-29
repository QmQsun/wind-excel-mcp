Attribute VB_Name = "ThisWorkbook"
Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Private WithEvents App As Application
Attribute App.VB_VarHelpID = -1


'Excel 打开WorkBook 事件
Private Sub App_WorkbookOpen(ByVal Wb As Workbook)
  If ((UCase(Wb.name)) = "WINDFUNC_S.XLAM") Then
    Exit Sub
  Else
    WorkbookRelink Wb
  End If
End Sub

Private Sub WorkbookRelink(ByVal Wb As Workbook)
  Dim MyPath As String
  Dim i As Integer
  
  On Error Resume Next
  
  If ((UCase(Wb.name)) = "WINDFUNC_S.XLAM") Then
    Exit Sub
  End If

  MyName = UCase("\" & ThisWorkbook.name)
  ' 定义需要检查的文件名后缀
  Dim fileNames() As Variant
  fileNames = Array( _
    UCase("\Wind函数.XLA"), _
    UCase("\WindFunc.xla"), _
    UCase("\WindFunc_s.xla"), _
    UCase("\WindFunc.xla") _
  )
  
  MyPath = UCase(ThisWorkbook.FullName)
  
  aLinks = Wb.LinkSources(xlExcelLinks)
  If Not IsEmpty(aLinks) Then
    For i = 1 To UBound(aLinks)
      Dim LinkFileName As String
      LinkFileName = UCase(aLinks(i))
      
      LinkName = Right(LinkFileName, Len(MyName))
      If (MyName = LinkName) And (MyPath <> LinkFileName) Then
        Wb.ChangeLink LinkFileName, MyPath, xlLinkTypeExcelLinks
      End If
      ' 检查所有可能的文件名后缀
      Dim j As Integer
      For j = LBound(fileNames) To UBound(fileNames)
        If Right(LinkFileName, Len(fileNames(j))) = fileNames(j) Then
          Wb.ChangeLink LinkFileName, MyPath, xlLinkTypeExcelLinks
          Exit For
        End If
      Next j
      
    Next i
  End If

End Sub


Private Sub Workbook_Open()
  If App Is Nothing Then
    Set App = Application
  End If
  
  Dim Wb As Workbook
  For i = 1 To Application.Workbooks.count
    Set Wb = Application.Workbooks(i)
    WorkbookRelink Wb
  Next i
End Sub

