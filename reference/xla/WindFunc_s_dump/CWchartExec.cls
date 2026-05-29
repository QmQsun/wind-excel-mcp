Attribute VB_Name = "CWchartExec"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Public WithEvents sht As Worksheet
Attribute sht.VB_VarHelpID = -1

Private ChartNum As Integer
Private FormulaSheet As Variant
Private FormulaCellRow As Variant
Private FormulaCellCol As Variant
Private ChartTop As Variant
Private ChartLeft As Variant
Private ChartWidth As Variant
Private ChartHeight As Variant
Private ChartType As String
Private DataSource As Range
Private SignalSource As Range
Private WindowSize As Integer

Private ChartName As String
Private ScrollName As String

'ÐÎÈç"H5"µÄ¸ñÊ½£¬×ª»»³ÉÐÐÁÐµÄÊý×Ö£¬ÒÔÊý×éÐÎÊ½·µ»ØÐÐºÍÁÐ
Function getRowCol(excelColRow As String) As Variant
    excelColRow = UCase(excelColRow)
    'Á½¸ö×ÖÄ¸
    If Asc(Mid(excelColRow, 2, 1)) >= 65 Then
        col2 = Asc(Mid(excelColRow, 2, 1)) - Asc("A") + 1
        col1 = Asc(Mid(excelColRow, 1, 1)) - Asc("A") + 1
        retCol = col1 * 26 + col2
        strlen = Len(excelColRow)
        strRow = Right(excelColRow, strlen - 2)
        retRow = val(strRow)
    'Ò»¸ö×ÖÄ¸
    Else
        retCol = Asc(Mid(excelColRow, 1, 1)) - Asc("A") + 1
        strlen = Len(excelColRow)
        strRow = Right(excelColRow, strlen - 1)
        retRow = val(strRow)
    End If
        
    getRowCol = Array(retRow, retCol)
End Function

'ÐÎÈç"A5:H10"µÄ¸ñÊ½£¬×ª»»³ÉÊý×Ö£¬·µ»ØÊý×é°üº¬¿ªÊ¼ÐÐ¡¢¿ªÊ¼ÁÐ¡¢½áÊøÐÐ¡¢½áÊøÁÐ
Function getStartEnd(Area As String) As Variant
    Dim StartCell As String
    Dim EndCell As String
    
    Dim StartRow As Integer
    Dim StartCol As Integer
    Dim EndRow As Integer
    Dim EndCol As Integer
    
    start_end = Split(Area, ":")
    StartCell = start_end(0)
    EndCell = start_end(1)
      
    StartRow = getRowCol(StartCell)(0)
    StartCol = getRowCol(StartCell)(1)
    EndRow = getRowCol(EndCell)(0)
    EndCol = getRowCol(EndCell)(1)
    
    getStartEnd = Array(StartRow, StartCol, EndRow, EndCol)
End Function

Function makeOffsetSeriesStr(sheetName As String, StartRow As Integer, StartCol As Integer, size As Integer)
   tmpStr = "=OFFSET(" & sheetName & "!R" & str(StartRow) & "C" & str(StartCol) & "," & FormulaSheet.name & "!R" & str(255 + ChartNum) & "C255,0," & size & ",1)"
   makeOffsetSeriesStr = Replace(tmpStr, " ", "")
   'makeOffsetSeriesStr = Format("=OFFSET(%s!R%dC%d,%s!R1C7,0,%d,1", [sheetName,startRow, startCol, sheetName, size])
End Function

Function makeOffsetSeriesStrFew(sheetName As String, StartRow As Integer, StartCol As Integer, size As Integer)
   tmpStr = "=OFFSET(" & sheetName & "!R" & str(StartRow) & "C" & str(StartCol) & "," & "0,0," & size & ",1)"
   makeOffsetSeriesStrFew = Replace(tmpStr, " ", "")
End Function

Function makeChartName(sheetName As String, longString As String)
    totalLen = Len(longString)
    sheetNameLen = Len(sheetName)
    makeChartName = Right(longString, totalLen - sheetNameLen - 1)
End Function


'À¯ÖòÍ¼
Private Sub candle(DataSource_ As Range, SignalSource_ As Range, size_ As Integer)
    Dim DataStartRow As Integer
    Dim DataStartCol As Integer
    Dim DataEndRow As Integer
    Dim DataEndCol As Integer
    
    Dim SignalStartRow As Integer
    Dim SignalStartCol As Integer
    Dim SignalEndRow As Integer
    Dim SignalEndCol As Integer

    chart_num = chart_num + 1
    
    DataStartRow = DataSource.Row
    DataStartCol = DataSource.Column
    DataEndRow = DataStartRow + DataSource.Rows.Count - 1
    DataEndCol = DataStartCol + DataSource.Columns.Count - 1
    
    If Not SignalSource_ Is Nothing Then
        SignalStartRow = SignalSource_.Row
        SignalStartCol = SignalSource_.Column
        SignalEndRow = SignalStartRow + SignalSource_.Rows.Count - 1
        SignalEndCol = SignalStartCol + SignalSource_.Columns.Count - 1
    End If
   
    Max = Application.WorksheetFunction.Max(DataSource.Worksheet.Range(DataSource.Worksheet.Cells(DataStartRow, DataStartCol + 1), DataSource.Worksheet.Cells(DataEndRow, DataEndCol)))
    Min = Application.WorksheetFunction.Min(DataSource.Worksheet.Range(DataSource.Worksheet.Cells(DataStartRow, DataStartCol + 1), DataSource.Worksheet.Cells(DataEndRow, DataEndCol)))
    Margin = (Max - Min) / 10

    ScrollName = " "
    'ÈôÊý¾ÝÌõÊý´óÓÚsizeÔò²åÈë¹ö¶¯Ìõ
    If DataEndRow - DataStartRow >= size_ Then
        FormulaSheet.ScrollBars.Add(ChartLeft, ChartTop + ChartHeight, ChartWidth, 15).Select
        With Selection
             .Value = 0
             .Min = 0
             .Max = (DataEndRow - DataStartRow - size_ + 1)
             .SmallChange = (size_ / 10)
             .LargeChange = 10
             .LinkedCell = FormulaSheet.name & "!$IU$" & Format(255 + ChartNum)         '$IU$256¡¢$IU$257 ...
             .Display3DShading = True
         End With
         ScrollName = Selection.name
    End If
    
    '´´½¨À¯ÖòÍ¼ËÄ¸öÏµÁÐÃû³Æ
    If DataEndRow - DataStartRow < size_ Then
            FormulaSheet.Names.Add name:="date" & Format(ChartNum), RefersToR1C1:= _
                makeOffsetSeriesStrFew(DataSource.Worksheet.name, DataStartRow, DataStartCol, DataSource.Rows.Count)
        
            FormulaSheet.Names.Add name:="open" & Format(ChartNum), RefersToR1C1:= _
                 makeOffsetSeriesStrFew(DataSource.Worksheet.name, DataStartRow, DataStartCol + 1, DataSource.Rows.Count)
        
            FormulaSheet.Names.Add name:="high" & Format(ChartNum), RefersToR1C1:= _
                makeOffsetSeriesStrFew(DataSource.Worksheet.name, DataStartRow, DataStartCol + 2, DataSource.Rows.Count)
        
            FormulaSheet.Names.Add name:="loww" & Format(ChartNum), RefersToR1C1:= _
                makeOffsetSeriesStrFew(DataSource.Worksheet.name, DataStartRow, DataStartCol + 3, DataSource.Rows.Count)
        
             FormulaSheet.Names.Add name:="close" & Format(ChartNum), RefersToR1C1:= _
                makeOffsetSeriesStrFew(DataSource.Worksheet.name, DataStartRow, DataStartCol + 4, DataSource.Rows.Count)
     Else
        
            FormulaSheet.Names.Add name:="date" & Format(ChartNum), RefersToR1C1:= _
                makeOffsetSeriesStr(DataSource.Worksheet.name, DataStartRow, DataStartCol, size_)
        
            FormulaSheet.Names.Add name:="open" & Format(ChartNum), RefersToR1C1:= _
                 makeOffsetSeriesStr(DataSource.Worksheet.name, DataStartRow, DataStartCol + 1, size_)
        
            FormulaSheet.Names.Add name:="high" & Format(ChartNum), RefersToR1C1:= _
                makeOffsetSeriesStr(DataSource.Worksheet.name, DataStartRow, DataStartCol + 2, size_)
        
            FormulaSheet.Names.Add name:="loww" & Format(ChartNum), RefersToR1C1:= _
                makeOffsetSeriesStr(DataSource.Worksheet.name, DataStartRow, DataStartCol + 3, size_)
        
            FormulaSheet.Names.Add name:="close" & Format(ChartNum), RefersToR1C1:= _
                makeOffsetSeriesStr(DataSource.Worksheet.name, DataStartRow, DataStartCol + 4, size_)
     End If
        
    '´´½¨ÐÅºÅµãÏµÁÐÃû³Æ
    If Not SignalSource_ Is Nothing Then
        For i = 0 To SignalSource_.Columns.Count - 1
            If SignalSource_.Rows.Count < size_ Then
                FormulaSheet.Names.Add name:="signal" & Format(i) & Format(ChartNum), RefersToR1C1:= _
                    makeOffsetSeriesStrFew(SignalSource_.Worksheet.name, SignalStartRow, SignalStartCol + i, DataSource.Rows.Count)
            Else
                FormulaSheet.Names.Add name:="signal" & Format(i) & Format(ChartNum), RefersToR1C1:= _
                    makeOffsetSeriesStr(SignalSource_.Worksheet.name, SignalStartRow, SignalStartCol + i, size_)
            End If
        Next i
    End If
   
    '»æÖÆÍ¼±í---À¯ÖòÍ¼
    FormulaSheet.Shapes.AddChart(, ChartLeft, ChartTop, ChartWidth, ChartHeight).Select
    ChartName = makeChartName(FormulaSheet.name, Selection.Parent.name)
    
    'É¾³ý×Ô¶¯Ìî³äµÄÏµÁÐ
    Count = ActiveChart.SeriesCollection.Count
    For i = 1 To Count
        ActiveChart.SeriesCollection(1).Delete
    Next i
    
    'Ìî³äÏµÁÐ
    ActiveChart.SeriesCollection.NewSeries
    ActiveChart.SeriesCollection(1).Values = "=" & FormulaSheet.name & "!open" & Format(ChartNum)
    ActiveChart.SeriesCollection.NewSeries
    ActiveChart.SeriesCollection(2).Values = "=" & FormulaSheet.name & "!high" & Format(ChartNum)
    ActiveChart.SeriesCollection.NewSeries
    ActiveChart.SeriesCollection(3).Values = "=" & FormulaSheet.name & "!loww" & Format(ChartNum)
    ActiveChart.SeriesCollection.NewSeries
    ActiveChart.SeriesCollection(4).Values = "=" & FormulaSheet.name & "!close" & Format(ChartNum)

    ActiveChart.SeriesCollection(4).XValues = "=" & FormulaSheet.name & "!date" & Format(ChartNum)

    ActiveChart.ChartType = xlStockOHLC
    
    With ActiveChart.ChartGroups(1)
    .UpBars.Interior.Color = RGB(176, 23, 31)
    .DownBars.Interior.Color = RGB(48, 128, 20)
    End With
    
    ActiveChart.Axes(xlValue).MinimumScale = Min
    ActiveChart.Axes(xlValue).MaximumScale = Max

    
    '»æÖÆÐÅºÅµã
    If Not SignalSource_ Is Nothing Then
        For i = 0 To SignalSource_.Columns.Count - 1
            ActiveChart.SeriesCollection.NewSeries
            ActiveChart.SeriesCollection(5 + i).Values = "=" & FormulaSheet.name & "!signal" & Format(i) & Format(ChartNum)
            ActiveChart.SeriesCollection(5 + i).Select
            ActiveChart.SeriesCollection(5 + i).AxisGroup = 2
            ActiveChart.SeriesCollection(5 + i).Select
            ActiveChart.SeriesCollection(5 + i).AxisGroup = 1
            ActiveChart.SeriesCollection(5 + i).Select
            Selection.MarkerStyle = 3
        Next i
    End If
        
    ActiveChart.Legend.Select
    Selection.Delete
    
End Sub

'Öù×´Í¼
Private Sub bar(DataSource_ As Range, SignalSource_ As Range, size_ As Integer)
    Dim DataStartRow As Integer
    Dim DataStartCol As Integer
    Dim DataEndRow As Integer
    Dim DataEndCol As Integer
    
    Dim SignalStartRow As Integer
    Dim SignalStartCol As Integer
    Dim SignalEndRow As Integer
    Dim SignalEndCol As Integer

    DataStartRow = DataSource.Row
    DataStartCol = DataSource.Column
    DataEndRow = DataStartRow + DataSource.Rows.Count - 1
    DataEndCol = DataStartCol + DataSource.Columns.Count - 1
    
    If Not SignalSource_ Is Nothing Then
        SignalStartRow = SignalSource_.Row
        SignalStartCol = SignalSource_.Column
        SignalEndRow = SignalStartRow + SignalSource_.Rows.Count - 1
        SignalEndCol = SignalStartCol + SignalSource_.Columns.Count - 1
    End If
   
    Max = Application.WorksheetFunction.Max(DataSource.Worksheet.Range(DataSource.Worksheet.Cells(DataStartRow, DataStartCol + 1), DataSource.Worksheet.Cells(DataEndRow, DataEndCol)))
    Min = Application.WorksheetFunction.Min(DataSource.Worksheet.Range(DataSource.Worksheet.Cells(DataStartRow, DataStartCol + 1), DataSource.Worksheet.Cells(DataEndRow, DataEndCol)))
    Margin = (Max - Min) / 10
    
    ScrollName = " "
    'ÈôÊý¾ÝÌõÊý´óÓÚsizeÔò²åÈë¹ö¶¯Ìõ
    If DataEndRow - DataStartRow >= size_ Then
        FormulaSheet.ScrollBars.Add(ChartLeft, ChartTop + ChartHeight, ChartWidth, 15).Select
        With Selection
             .Value = 0
             .Min = 0
             .Max = (DataEndRow - DataStartRow - size_ + 1)
             .SmallChange = (size_ / 10)
             .LargeChange = 10
             .LinkedCell = FormulaSheet.name & "!$IU$" & Format(255 + ChartNum)         '$IU$256¡¢$IU$257 ...
             .Display3DShading = True
         End With
         ScrollName = Selection.name
    End If
    
    '´´½¨ÏµÁÐÃû³Æ
    If DataEndRow - DataStartRow < size_ Then
            FormulaSheet.Names.Add name:="date" & Format(ChartNum), RefersToR1C1:= _
                makeOffsetSeriesStrFew(DataSource.Worksheet.name, DataStartRow, DataStartCol, DataSource.Rows.Count)
        
            FormulaSheet.Names.Add name:="value" & Format(ChartNum), RefersToR1C1:= _
                 makeOffsetSeriesStrFew(DataSource.Worksheet.name, DataStartRow, DataStartCol + 1, DataSource.Rows.Count)
                 
     Else
        
            FormulaSheet.Names.Add name:="date" & Format(ChartNum), RefersToR1C1:= _
                makeOffsetSeriesStr(DataSource.Worksheet.name, DataStartRow, DataStartCol, size_)
        
            FormulaSheet.Names.Add name:="value" & Format(ChartNum), RefersToR1C1:= _
                 makeOffsetSeriesStr(DataSource.Worksheet.name, DataStartRow, DataStartCol + 1, size_)
    End If
    
    '´´½¨ÐÅºÅµãÏµÁÐÃû³Æ
    If Not SignalSource_ Is Nothing Then
        For i = 0 To SignalSource_.Columns.Count - 1
            If SignalSource_.Rows.Count < size_ Then
                FormulaSheet.Names.Add name:="signal" & Format(i) & Format(ChartNum), RefersToR1C1:= _
                    makeOffsetSeriesStrFew(SignalSource_.Worksheet.name, SignalStartRow, SignalStartCol + i, DataSource.Rows.Count)
            Else
                FormulaSheet.Names.Add name:="signal" & Format(i) & Format(ChartNum), RefersToR1C1:= _
                    makeOffsetSeriesStr(SignalSource_.Worksheet.name, SignalStartRow, SignalStartCol + i, size_)
            End If
        Next i
    End If
   
    '»æÖÆÍ¼±í---Öù×´Í¼
    FormulaSheet.Shapes.AddChart(, ChartLeft, ChartTop, ChartWidth, ChartHeight).Select
    ChartName = makeChartName(FormulaSheet.name, Selection.Parent.name)

    'É¾³ý×Ô¶¯Ìî³äµÄÏµÁÐ
    Count = ActiveChart.SeriesCollection.Count
    For i = 1 To Count
        ActiveChart.SeriesCollection(1).Delete
    Next i
    
    'Ìî³äÏµÁÐ
    ActiveChart.SeriesCollection.NewSeries
    ActiveChart.SeriesCollection(1).Values = "=" & FormulaSheet.name & "!value" & Format(ChartNum)
    ActiveChart.SeriesCollection(1).XValues = "=" & FormulaSheet.name & "!date" & Format(ChartNum)
    ActiveChart.ChartType = xlColumnClustered
    
    ActiveChart.Axes(xlValue).MinimumScale = 0
    ActiveChart.Axes(xlValue).MaximumScale = Max
    'ActiveChart.Axes(xlValue).TickLabels.NumberFormatLocal = "##0.000"
    ActiveChart.Axes(xlCategory).CategoryType = xlCategoryScale
    
    '»æÖÆÐÅºÅµã
    If Not SignalSource_ Is Nothing Then
        For i = 0 To SignalSource_.Columns.Count - 1
            ActiveChart.SeriesCollection.NewSeries
            ActiveChart.SeriesCollection(2 + i).Values = "=" & FormulaSheet.name & "!signal" & Format(i) & Format(ChartNum)
            ActiveChart.SeriesCollection(2 + i).ChartType = xlXYScatter
            ActiveChart.SeriesCollection(2 + i).Select
            Selection.MarkerStyle = 3
        Next i
    End If
    
    ActiveChart.Legend.Select
    Selection.Delete
    
End Sub

'ÕÛÏßÍ¼
Private Sub line(DataSource_ As Range, SignalSource_ As Range, size_ As Integer)
    Dim DataStartRow As Integer
    Dim DataStartCol As Integer
    Dim DataEndRow As Integer
    Dim DataEndCol As Integer
    
    Dim SignalStartRow As Integer
    Dim SignalStartCol As Integer
    Dim SignalEndRow As Integer
    Dim SignalEndCol As Integer

    DataStartRow = DataSource.Row
    DataStartCol = DataSource.Column
    DataEndRow = DataStartRow + DataSource.Rows.Count - 1
    DataEndCol = DataStartCol + DataSource.Columns.Count - 1
    
    If Not SignalSource_ Is Nothing Then
        SignalStartRow = SignalSource_.Row
        SignalStartCol = SignalSource_.Column
        SignalEndRow = SignalStartRow + SignalSource_.Rows.Count - 1
        SignalEndCol = SignalStartCol + SignalSource_.Columns.Count - 1
    End If
    
    'DataÖÐ°üº¬ÁËÈÕÆÚÁÐ£¬Òª³ýÈ¥
    DataColCount = DataEndCol - DataStartCol
    SignalColCount = SignalEndCol - SignalStartCol + 1
   
    On Error Resume Next
    Max = Application.WorksheetFunction.Max(DataSource.Worksheet.Range(DataSource.Worksheet.Cells(DataStartRow, DataStartCol + 1), DataSource.Worksheet.Cells(DataEndRow, DataEndCol)))
    Min = Application.WorksheetFunction.Min(DataSource.Worksheet.Range(DataSource.Worksheet.Cells(DataStartRow, DataStartCol + 1), DataSource.Worksheet.Cells(DataEndRow, DataEndCol)))
    Margin = (Max - Min) / 10
    
    ScrollName = " "
    'ÈôÊý¾ÝÌõÊý´óÓÚsizeÔò²åÈë¹ö¶¯Ìõ
    If DataEndRow - DataStartRow >= size_ Then
        FormulaSheet.ScrollBars.Add(ChartLeft, ChartTop + ChartHeight, ChartWidth, 15).Select
        With Selection
             .Value = 0
             .Min = 0
             .Max = (DataEndRow - DataStartRow - size_ + 1)
             .SmallChange = (size_ / 10)
             .LargeChange = 10
             .LinkedCell = FormulaSheet.name & "!$IU$" & Format(255 + ChartNum)         '$IU$256¡¢$IU$257 ...
             .Display3DShading = True
         End With
         ScrollName = Selection.name
    End If
    
    '´´½¨ÈÕÆÚÏµÁÐÃû³Æ
    If DataEndRow - DataStartRow < size_ Then
            FormulaSheet.Names.Add name:="date" & Format(ChartNum), RefersToR1C1:= _
                makeOffsetSeriesStrFew(DataSource.Worksheet.name, DataStartRow, DataStartCol, DataSource.Rows.Count)
    Else
            FormulaSheet.Names.Add name:="date" & Format(ChartNum), RefersToR1C1:= _
                makeOffsetSeriesStr(DataSource.Worksheet.name, DataStartRow, DataStartCol, size_)
    End If
         
    '´´½¨Êý¾ÝÏµÁÐÃû³Æ
    If DataEndRow - DataStartRow < size_ Then
        For i = 0 To DataColCount - 1
            FormulaSheet.Names.Add name:="value" & Format(i) & Format(ChartNum), RefersToR1C1:= _
                makeOffsetSeriesStrFew(DataSource.Worksheet.name, DataStartRow, DataStartCol + 1 + i, DataSource.Rows.Count)
        Next i
    Else
        For i = 0 To DataColCount - 1
            FormulaSheet.Names.Add name:="value" & Format(i) & Format(ChartNum), RefersToR1C1:= _
                makeOffsetSeriesStr(DataSource.Worksheet.name, DataStartRow, DataStartCol + 1 + i, size_)
        Next i
    End If
            
    '´´½¨ÐÅºÅµãÏµÁÐÃû³Æ
    If Not SignalSource_ Is Nothing Then
        For i = 0 To SignalSource_.Columns.Count - 1
            If SignalSource_.Rows.Count < size_ Then
                FormulaSheet.Names.Add name:="signal" & Format(i) & Format(ChartNum), RefersToR1C1:= _
                    makeOffsetSeriesStrFew(SignalSource_.Worksheet.name, SignalStartRow, SignalStartCol + i, DataSource.Rows.Count)
            Else
                FormulaSheet.Names.Add name:="signal" & Format(i) & Format(ChartNum), RefersToR1C1:= _
                    makeOffsetSeriesStr(SignalSource_.Worksheet.name, SignalStartRow, SignalStartCol + i, size_)
            End If
        Next i
    End If
               
   
    '»æÖÆÍ¼±í---ÕÛÏßÍ¼
    FormulaSheet.Shapes.AddChart(, ChartLeft, ChartTop, ChartWidth, ChartHeight).Select
    ChartName = makeChartName(FormulaSheet.name, Selection.Parent.name)
    
    'É¾³ý×Ô¶¯Ìî³äµÄÏµÁÐ
    Count = ActiveChart.SeriesCollection.Count
    For i = 1 To Count
        ActiveChart.SeriesCollection(1).Delete
    Next i
    
    ActiveChart.ChartType = xlLine
    ActiveChart.Axes(xlValue).MinimumScaleIsAuto = True
    ActiveChart.Axes(xlValue).MaximumScaleIsAuto = True
'   ActiveChart.Axes(xlValue).MajorUnit = Int((Max - Min) / 5)
    ActiveChart.Axes(xlCategory).CategoryType = xlCategoryScale
        
    On Error Resume Next
    '»æÖÆÊý¾ÝÕÛÏß
    For i = 1 To DataColCount
        ActiveChart.SeriesCollection.NewSeries
        'Ô­À´µÄ·½Ê½
        'ActiveChart.SeriesCollection(i).Values = "=" & FormulaSheet.name & "!" & Replace("value" & str(i - 1), " ", "")
        
        'ÏÖÔÚÃ¿¸öÏµÁÐ¶¼¼ÓÉÏÈÕÆÚ
        para2 = FormulaSheet.name & "!date" & Format(ChartNum)
        para3 = FormulaSheet.name & "!value" & Format(i - 1) & Format(ChartNum)
        para4 = Format(i)
        formulaStr = "=SERIES(," & para2 & "," & para3 & "," & para4 & ")"
        ActiveChart.SeriesCollection(i).Formula = formulaStr
        ActiveChart.SeriesCollection(i).MarkerStyle = xlMarkerStyleNone  'ÕÛÏßµãÎÞ±ê¼Ç
    Next i
    
    'ÌîÈÕÆÚÖá
    ActiveChart.SeriesCollection(1).XValues = "=" & FormulaSheet.name & "!date"
    
    '»æÖÆÐÅºÅµã
    If Not SignalSource_ Is Nothing Then
        For i = 1 To SignalColCount
            ActiveChart.SeriesCollection.NewSeries
            ActiveChart.SeriesCollection(DataColCount + i).Values = "=" & FormulaSheet.name & "!signal" & Format(i - 1) & Format(ChartNum)
            ActiveChart.SeriesCollection(DataColCount + i).ChartType = xlXYScatter
            ActiveChart.SeriesCollection(DataColCount + i).Select
            Selection.MarkerStyle = 3
        Next i
    End If
    
    ActiveChart.Legend.Select
    Selection.Delete
    
End Sub

Public Sub setPara(chart_num As Integer, FormulaSheet_ As Variant, Row_ As Variant, Col_ As Variant, ChartType_ As String, DataSource_ As Range, SignalSource_ As Range, WindowSize_ As Integer)
    ChartNum = chart_num
    Set FormulaSheet = FormulaSheet_
    ChartType = ChartType_
    Set DataSource = DataSource_
    Set SignalSource = SignalSource_
    WindowSize = WindowSize_
    
    FormulaCellRow = Row_
    FormulaCellCol = Col_
    
    ChartTop = FormulaSheet.Range(FormulaSheet.Cells(1, 1), FormulaSheet.Cells(Row_, Col_)).Height
    If Col_ > 1 Then
        ChartLeft = FormulaSheet.Range(FormulaSheet.Cells(1, 1), FormulaSheet.Cells(Row_, Col_ - 1)).Width
    Else
        ChartLeft = 0
    End If
        
    '¸ß20¸öµ¥Ôª¸ñ£¬¿í10¸öµ¥Ôª¸ñ
    ChartHeight = FormulaSheet.Range(FormulaSheet.Cells(Row_ + 1, Col_), FormulaSheet.Cells(Row_ + 20, Col_ + 9)).Height
    ChartWidth = FormulaSheet.Range(FormulaSheet.Cells(Row_ + 1, Col_), FormulaSheet.Cells(Row_ + 20, Col_ + 9)).Width
    
End Sub

Function IsChange()
    Dim strFormula As String
    Dim strComment As String
    
    'Ã»ÓÐÅú×¢
    If FormulaSheet.Cells(FormulaCellRow, FormulaCellCol).Comment Is Nothing Then
        IsChange = True
        Exit Function
    End If
    
    strFormula = FormulaSheet.Cells(FormulaCellRow, FormulaCellCol).Formula
    strComment = FormulaSheet.Cells(FormulaCellRow, FormulaCellCol).Comment.Text
    commentArray = Split(strComment, ";")
    
    'ÓÐÅú×¢£¬µ«²»ÊÇwchart²úÉú
    If "WCHART" <> commentArray(0) Then
        'É¾µôÅú×¢
        FormulaSheet.Cells(FormulaCellRow, FormulaCellCol).ClearComments
        IsChange = True
        Exit Function
    End If
    
    'Åú×¢·´Ó¦¹«Ê½·¢ÉúÁË¸Ä±ä
    If strFormula <> commentArray(1) Then
        'É¾µôÍ¼¡¢¹ö¶¯Ìõ¡¢Åú×¢
        On Error Resume Next
        FormulaSheet.ChartObjects(commentArray(2)).Activate
        Selection.Cut
        FormulaSheet.Shapes(commentArray(3)).Select
        Selection.Cut
        FormulaSheet.Cells(FormulaCellRow, FormulaCellCol).ClearComments
        
        IsChange = True
        Exit Function
    End If
    
    IsChange = False
End Function

Private Sub sht_Change(ByVal Target As Range)
    Dim strComment As String
    On Error GoTo ren
    Set wchartExeObj.sht = Nothing
    Set wchartExeObj = Nothing
       
    If IsChange() = True Then
        If ChartType = "candle" Then
           Call candle(DataSource, SignalSource, WindowSize)
        ElseIf ChartType = "bar" Then
           Call bar(DataSource, SignalSource, WindowSize)
        ElseIf ChartType = "line" Then
           Call line(DataSource, SignalSource, WindowSize)
        'tickÍ¼Ò²Ê¹ÓÃÕÛÏßÍ¼
        ElseIf ChartType = "tick" Then
           Call line(DataSource, SignalSource, WindowSize)
        End If
        
        'Ìí¼Ówchart×¢ÊÍ
        strComment = "WCHART;"
        strComment = strComment + FormulaSheet.Cells(FormulaCellRow, FormulaCellCol).Formula
        strComment = strComment + ";"
        strComment = strComment + ChartName
        strComment = strComment + ";"
        strComment = strComment + ScrollName
        FormulaSheet.Cells(FormulaCellRow, FormulaCellCol).AddComment
        FormulaSheet.Cells(FormulaCellRow, FormulaCellCol).Comment.Visible = False
        FormulaSheet.Cells(FormulaCellRow, FormulaCellCol).Comment.Text Text:=strComment
        
        'ÉèÖÃ×ÖÌå
        FormulaSheet.Cells(FormulaCellRow, FormulaCellCol).Select
        With Selection.Font
            .Color = -16776961
            .Bold = True
        End With
    End If
ren:
End Sub





