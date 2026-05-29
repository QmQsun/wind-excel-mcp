Attribute VB_Name = "NewFunc1"
Public chart_num As Integer

#If Win64 Then
    Public Declare PtrSafe Function WindFunc Lib "WDF.dll" _
      (FuncCode As String, ParamCount As Long, XY As Long, Param1 As Variant, Optional Param2 As Variant = Null, Optional Param3 As Variant = Null, _
      Optional Param4 As Variant = Null, Optional Param5 As Variant = Null, Optional Param6 As Variant = Null, Optional Param7 As Variant = Null, _
      Optional Param8 As Variant = Null, Optional Param9 As Variant = Null, Optional Param10 As Variant = Null, Optional Param11 As Variant = Null) As Variant

    Public Declare PtrSafe Function WindFunc2 Lib "WDF.dll" _
      (FuncCode As String, ParamCount As Long, XY As Long, Param1 As Variant, Optional Param2 As Variant = Null, Optional Param3 As Variant = Null, _
      Optional Param4 As Variant = Null, Optional Param5 As Variant = Null, Optional Param6 As Variant = Null, Optional Param7 As Variant = Null, _
      Optional Param8 As Variant = Null, Optional Param9 As Variant = Null, Optional Param10 As Variant = Null, Optional Param11 As Variant = Null) As Variant

    Public Declare PtrSafe Function WindFuncWithItem Lib "WDF.dll" _
      (FuncCode As String, ParamCount As Long, XY As Long, Param1 As Variant, Optional Param2 As Variant = Null, Optional Param3 As Variant = Null, _
      Optional Param4 As Variant = Null, Optional Param5 As Variant = Null, Optional Param6 As Variant = Null, Optional Param7 As Variant = Null, _
      Optional Param8 As Variant = Null, Optional Param9 As Variant = Null, Optional Param10 As Variant = Null, Optional Param11 As Variant = Null) As Variant

    Public Declare PtrSafe Function WindFuncItemDist Lib "WDF.dll" _
      (FuncCode As String, ParamCount As Long, XY As Long, Param1 As Variant, Optional Param2 As Variant = Null, Optional Param3 As Variant = Null, _
      Optional Param4 As Variant = Null, Optional Param5 As Variant = Null, Optional Param6 As Variant = Null, Optional Param7 As Variant = Null, _
      Optional Param8 As Variant = Null, Optional Param9 As Variant = Null, Optional Param10 As Variant = Null, Optional Param11 As Variant = Null) As Variant

    Public Declare PtrSafe Function WindBCHZFunc Lib "WDF.dll" (Param1 As Variant, Param2 As Variant, Param3 As Variant, Param4 As Variant, Param5 As Variant) As Variant
    
    Public Declare PtrSafe Function SafeWindCode Lib "WDF.dll" (code As Variant, CodeType As String) As Variant

    Public Declare PtrSafe Function WindHisQuote Lib "WDF.dll" (param As Variant) As Variant

    Public Declare PtrSafe Function TD_ Lib "WDF.dll" (DealDate As Date) As Variant

    Public Declare PtrSafe Function BatchWindFuncsAPI Lib "WDF.dll" (AFuncDatas As Variant) As Variant

    Public Declare PtrSafe Function WindEDB Lib "WDF.dll" (data As String) As Variant

    '多值函数
    Public Declare PtrSafe Function WindWsd Lib "WDF.dll" (param As Variant) As Variant

    Public Declare PtrSafe Function WindWSI Lib "WDF.dll" (CodeType As String) As Variant

    Public Declare PtrSafe Function WindWST Lib "WDF.dll" (CodeType As String) As Variant

    Public Declare PtrSafe Function WindWsx Lib "WDF.dll" (Subfunc As Long, param As Variant) As Variant
    
    Public Declare PtrSafe Function WindWfr Lib "WDF.dll" (param As Variant) As Variant

    '简称找交易代码
    Public Declare PtrSafe Function To_TradeCodeAPI Lib "WDF.dll" (ShortName As String) As Variant

    '简称找WindCode
    Public Declare PtrSafe Function To_WindCodeAPI Lib "WDF.dll" (ShortName As String) As Variant

    Public Declare PtrSafe Function IsAStock Lib "WDF.dll" (CodeType As String) As Variant

    Public Declare PtrSafe Function IsIndStock Lib "WDF.dll" (CodeType As String) As Variant

    '是否A股或指数股
    Public Declare PtrSafe Function IsAorIndexStock Lib "WDF.dll" (CodeType As String) As Variant
    
    '是否港股
    Public Declare PtrSafe Function IsHKStock Lib "WDF.dll" (CodeType As String) As Variant

    '简称找WindCode，可选参数：市场
    Public Declare PtrSafe Function To_WindCodeOMKTAPI Lib "WDF.dll" (ShortName As String, Optional Market As String) As Variant

    'RemoveTabChar
    Public Declare PtrSafe Function RemoveTabChar Lib "WDF.dll" (str As Variant) As Variant

    'WDFTMProcedure
    Public Declare PtrSafe Function WDFTMProcedure_ Lib "WDF.dll" () As Long

#Else
    Public Declare Function WindFunc Lib "WDF.dll" _
      (FuncCode As String, ParamCount As Long, XY As Long, Param1 As Variant, Optional Param2 As Variant = Null, Optional Param3 As Variant = Null, _
      Optional Param4 As Variant = Null, Optional Param5 As Variant = Null, Optional Param6 As Variant = Null, Optional Param7 As Variant = Null, _
      Optional Param8 As Variant = Null, Optional Param9 As Variant = Null, Optional Param10 As Variant = Null, Optional Param11 As Variant = Null) As Variant
 
    Public Declare Function WindFunc2 Lib "WDF.dll" _
      (FuncCode As String, ParamCount As Long, XY As Long, Param1 As Variant, Optional Param2 As Variant = Null, Optional Param3 As Variant = Null, _
      Optional Param4 As Variant = Null, Optional Param5 As Variant = Null, Optional Param6 As Variant = Null, Optional Param7 As Variant = Null, _
      Optional Param8 As Variant = Null, Optional Param9 As Variant = Null, Optional Param10 As Variant = Null, Optional Param11 As Variant = Null) As Variant

    Public Declare Function WindFuncWithItem Lib "WDF.dll" _
      (FuncCode As String, ParamCount As Long, XY As Long, Param1 As Variant, Optional Param2 As Variant = Null, Optional Param3 As Variant = Null, _
      Optional Param4 As Variant = Null, Optional Param5 As Variant = Null, Optional Param6 As Variant = Null, Optional Param7 As Variant = Null, _
      Optional Param8 As Variant = Null, Optional Param9 As Variant = Null, Optional Param10 As Variant = Null, Optional Param11 As Variant = Null, Optional Param12 As Variant = Null) As Variant

    Public Declare Function WindFuncItemDist Lib "WDF.dll" _
      (FuncCode As String, ParamCount As Long, XY As Long, Param1 As Variant, Optional Param2 As Variant = Null, Optional Param3 As Variant = Null, _
      Optional Param4 As Variant = Null, Optional Param5 As Variant = Null, Optional Param6 As Variant = Null, Optional Param7 As Variant = Null, _
      Optional Param8 As Variant = Null, Optional Param9 As Variant = Null, Optional Param10 As Variant = Null, Optional Param11 As Variant = Null, Optional Param12 As Variant = Null) As Variant

    Public Declare Function WindBCHZFunc Lib "WDF.dll" (Param1 As Variant, Param2 As Variant, Param3 As Variant, Param4 As Variant, Param5 As Variant) As Variant
 
    Public Declare Function SafeWindCode Lib "WDF.dll" (code As Variant, CodeType As String) As Variant

    Public Declare Function WindHisQuote Lib "WDF.dll" (param As Variant) As Variant

    Public Declare Function TD_ Lib "WDF.dll" (DealDate As Date) As Variant

    Public Declare Function BatchWindFuncsAPI Lib "WDF.dll" (AFuncDatas As Variant) As Variant

    Public Declare Function WindEDB Lib "WDF.dll" (data As String) As Variant

    '多值函数
    Public Declare Function WindWsd Lib "WDF.dll" (param As Variant) As Variant

    Public Declare Function WindWSI Lib "WDF.dll" (CodeType As String) As Variant

    Public Declare Function WindWST Lib "WDF.dll" (CodeType As String) As Variant

    Public Declare Function WindWsx Lib "WDF.dll" (Subfunc As Long, param As Variant) As Variant
    
    Public Declare Function WindWfr Lib "WDF.dll" (param As Variant) As Variant

    '简称找交易代码
    Public Declare Function To_TradeCodeAPI Lib "WDF.dll" (ShortName As String) As Variant

    '简称找WindCode
    Public Declare Function To_WindCodeAPI Lib "WDF.dll" (ShortName As String) As Variant

    Public Declare Function IsAStock Lib "WDF.dll" (CodeType As String) As Variant

    Public Declare Function IsIndStock Lib "WDF.dll" (CodeType As String) As Variant

    '是否A股或指数股
    Public Declare Function IsAorIndexStock Lib "WDF.dll" (CodeType As String) As Variant
    
    '是否港股
    Public Declare Function IsHKStock Lib "WDF.dll" (CodeType As String) As Variant

    '简称找WindCode，可选参数：市场
    Public Declare Function To_WindCodeOMKTAPI Lib "WDF.dll" (ShortName As String, Optional Market As String) As Variant

    'RemoveTabChar
    Public Declare Function RemoveTabChar Lib "WDF.dll" (str As Variant) As Variant

    'WDFTMProcedure
    Public Declare Function WDFTMProcedure_ Lib "WDF.dll" () As Long
#End If

Private Type GUID
        Data1   As Long
        Data2   As Long
        Data3   As Long
        Data4(8)   As Byte
End Type

#If Win64 Then
    Private Declare PtrSafe Function CoCreateGuid Lib "ole32.dll " (pguid As GUID) As Long
    Private Declare PtrSafe Function StringFromGUID2 Lib "ole32.dll " (rguid As Any, ByVal lpstrClsId As LongPtr, ByVal cbMax As Long) As Long
#Else
    Private Declare Function CoCreateGuid Lib "ole32.dll " (pguid As GUID) As Long
    Private Declare Function StringFromGUID2 Lib "ole32.dll " (rguid As Any, ByVal lpstrClsId As Long, ByVal cbMax As Long) As Long
#End If

'Wchart执行类对象
Public wchartExeObj

Sub WDFTMProcedure()
    WDFTMProcedure_
End Sub

'取GUID码
'参数:
'返回值:STRING,一个GUID码.
Private Function GetGUIDCode() As String
    Dim uGUID     As GUID
    Dim sGUID     As String
    Dim bGUID()     As Byte
    Dim lLen     As Long
    Dim RetVal     As Long
    
    lLen = 40
    bGUID = String(lLen, 0)
    CoCreateGuid uGUID     '把结构转换为一个可显示的字符串
    RetVal = StringFromGUID2(uGUID, bGUID(0), lLen)
    sGUID = bGUID
    If (Asc(Mid$(sGUID, RetVal, 1)) = 0) Then RetVal = RetVal - 1
    GetGUIDCode = Left$(sGUID, RetVal)
End Function

Sub AutoCalcSetBtnClick()
  Dim dg As Dialog
  Set dg = Application.Dialogs(xlDialogOptionsCalculation)
  dg.Show
End Sub


Function SafeWindCodeMacro(code As Variant, CodeType As String) As Variant
    SafeWindCodeMacro = SafeWindCode(code, CodeType)
End Function

Function BatchWindFuncs(AFuncDatas As Variant) As Variant
    BatchWindFuncs = BatchWindFuncsAPI(AFuncDatas)
End Function

Function IsStockA(stock As String) As Variant
  IsStockA = IsAStock(stock)
End Function
Function IsStockAorIndex(stock As String) As Variant
  IsStockAorIndex = IsAorIndexStock(stock)
End Function

Function IsStockHK(stock As String) As Variant
  IsStockHK = IsHKStock(stock)
End Function

Function IsStockInd(stock As String) As Variant
  IsStockInd = IsIndStock(stock)
End Function

Function To_WindCodeOMKT(stock As String, Optional Market As String) As Variant
    To_WindCodeOMKT = To_WindCodeOMKTAPI(stock, Market)
End Function
            
            
'取正确的币种
Function GetValidCurType(Optional CurType As Variant) As String
On Error Resume Next
  If (IsMissing(CurType) Or IsEmpty(CurType) Or IsNull(CurType)) Then
    GetValidCurType = "CUR=O"
  ElseIf VarType(CurType) = vbString Then
    If CurType = "" Then
      GetValidCurType = "CUR=O"
    Else
      GetValidCurType = LCase(CurType)
    End If
  End If
'Dim sCurType As String
'  GetValidCurType = "BB"
'  If (IsMissing(CurType) Or IsEmpty(CurType) Or IsNull(CurType)) Then
'      GetValidCurType = "BB"
'  ElseIf VarType(CurType) = vbString Then
'    If InStr(1, Trim(CurType), "cur", 1) = 1 Then
'      sCurType = Mid(Trim(CurType), InStr(1, Trim(CurType), "=", 1) + 1, Len(Trim(CurType)) - InStr(1, Trim(CurType), "=", 1))
'    End If
'  End If
'
'  If LCase(sCurType) = "original" Or LCase(sCurType) = "o" Then
'    GetValidCurType = "BB"
'  Else
'    GetValidCurType = sCurType
'  End If
    
End Function

Private Function IsValidISINCountryCode(isin As String) As Boolean
    ' 提取ISIN的前两位作为国家/地区代码
    Dim code As String
    code = UCase(Left(isin, 2))

    ' 使用Select Case验证国家/地区代码是否有效
    Select Case code
        Case "AE", "AI", "AM", "AN", "AO", "AR", "AT", "AU", "AZ", "BA", "BB", "BE", "BG", "BH", "BM", "BO", "BS", "BW", "BY", "BZ", "CA", "CH", "CI", _
             "CK", "CL", "CM", "CN", "CO", "CR", "CS", "CV", "CW", "CY", "CZ", "DE", "DK", "DO", "DU", "EE", "EG", "ES", "EU", "FI", "FK", "FO", "FR", "GA", "GB", "GE", _
             "GG", "GH", "GI", "GR", "GT", "HK", "HN", "HR", "HU", "IC", "ID", "IE", "IL", "IM", "IN", "IS", "IT", "JB", "JE", "JM", "JO", "JP", "KE", "KN", "KR", "KV", _
             "KW", "KY", "KZ", "LB", "LI", "LK", "LR", "LT", "LU", "LV", "MA", "MC", "ME", "MH", "MK", "MN", "MO", "MT", "MU", "MX", "MY", "NA", "NG", "NI", "NL", "NO", _
             "NZ", "OM", "PA", "PG", "PH", "PK", "PL", "PR", "PT", "PY", "QA", "QS", "RO", "RS", "RW", "SA", "SC", "SD", "SE", "SG", "SI", "SK", "SM", "SN", _
             "SV", "TH", "TR", "TW", "TZ", "U5", "UA", "UN", "US", "UY", "VE", "VG", "VI", "VN", "XF", "XS", "YY", "ZA", "ZM", "ZW"
            IsValidISINCountryCode = True
        Case Else
            IsValidISINCountryCode = False
    End Select
End Function

Private Function GetISINChecksum(isin As String) As Integer
    Dim digits As String
    digits = ""

    ' 将字母转换为数字
    For i = 1 To Len(isin) - 1
        Dim currentChar As String
        currentChar = Mid(isin, i, 1)
        IsAlpha = (UCase(currentChar) >= "A" And UCase(currentChar) <= "Z")
        If IsAlpha Then
            Dim nvalue As Integer
            nvalue = Asc(UCase(currentChar)) - Asc("A") + 10
            digits = digits & CStr(nvalue)
        Else
            digits = digits & currentChar
        End If
    Next i

    ' 计算校验和
    Dim sum As Integer
    sum = 0
    Dim doubleDigit As Boolean
    doubleDigit = True

    For i = Len(digits) To 1 Step -1
        Dim digit As Integer
        digit = CInt(Mid(digits, i, 1))

        If doubleDigit Then
            digit = digit * 2
            If digit > 9 Then
                digit = (digit \ 10) + (digit Mod 10)
            End If
        End If

        sum = sum + digit
        doubleDigit = Not doubleDigit
    Next i

    GetISINChecksum = (10 - (sum Mod 10)) Mod 10
End Function

Private Function ValidateISINChecksum(isin As String) As Boolean
    Dim calculatedChecksum As Integer
    calculatedChecksum = GetISINChecksum(isin)

    Dim actualChecksum As Integer
    actualChecksum = CInt(Mid(isin, 12, 1))

    ValidateISINChecksum = (calculatedChecksum = actualChecksum)
End Function
            
Function IsValidISIN(ByVal strISIN As String) As Boolean
    Dim i As Integer
    Dim charValue As Integer
    Dim sum As Integer
    Dim checkDigit As Integer
    Dim tempStr As String

    ' 检查长度是否为12位
    If Len(strISIN) <> 12 Then
        IsValidISIN = False
        Exit Function
    End If

    ' 检查前两位是否为字母(国家代码)
    If Not (UCase(Mid(strISIN, 1, 1)) >= "A" And UCase(Mid(strISIN, 1, 1)) <= "Z") Or _
       Not (UCase(Mid(strISIN, 2, 1)) >= "A" And UCase(Mid(strISIN, 2, 1)) <= "Z") Then
        IsValidISIN = False
        Exit Function
    End If

    ' 检查字符是否都是字母或数字
    For i = 3 To 11
        If Not (UCase(Mid(strISIN, i, 1)) >= "A" And UCase(Mid(strISIN, i, 1)) <= "Z") And _
           Not (Mid(strISIN, i, 1) >= "0" And Mid(strISIN, i, 1) <= "9") Then
            IsValidISIN = False
            Exit Function
        End If
    Next i
    ' 最后一位是数字
    If Not (Mid(strISIN, 12, 1) >= "0" And Mid(strISIN, i, 1) <= "9") Then
        IsValidISIN = False
        Exit Function
    End If

    If Not IsValidISINCountryCode(strISIN) Then
        IsValidISIN = False
        Exit Function
    End If

    IsValidISIN = ValidateISINChecksum(strISIN)
End Function

Function GetValidCode(CodeValue As Variant, CodeType As String) As String
On Error Resume Next
Dim i As Integer
Dim s As String


s = CStr(CodeValue)
s = RemoveTabChar(s)
s = UCase(s)

'针对.HKS/.HKZ / .SHN /.SZN进行特殊处理(虚拟代码)
If (Right(s, 4) = ".HKS" Or Right(s, 4) = ".HKZ" Or Right(s, 4) = ".SHN" Or Right(s, 4) = ".SZN") Then
    Dim prefix As String
    prefix = Left(s, InStr(s, ".") - 1)
    ' 检查前缀是否为1-8位纯数字
    If Len(prefix) >= 1 And Len(prefix) <= 8 And IsNumeric(prefix) Then
        s = Left(s, Len(s) - 1)
    End If
End If

'如果客户输入的已经是windCode，直接返回
If InStr(s, ".") > 0 Then
  GetValidCode = s
  Exit Function
End If

If IsValidISIN(s) Then
    GetValidCode = s
    Exit Function
End If

If Len(s) > 0 Then
  '港股如果不足4位，前面补0
  If CodeType = "HKS" Then
    If Len(s) >= 4 Or Not IsNumeric(s) Then
      GetValidCode = s & ".HK"
    Else
      If val(s) <> 0 Then
        For i = 1 To 4 - Len(s)
          s = "0" & s
        Next i
        GetValidCode = s & ".HK"
      End If
    End If
    Exit Function
  End If

 '沪深股票如果不足6位，前面补0
  If Len(s) >= 6 Or Not IsNumeric(s) Then
    GetValidCode = s & "^" & CodeType
  Else
    If val(s) <> 0 Then
      For i = 1 To 6 - Len(s)
        s = "0" & s
      Next i
      GetValidCode = s & "^" & CodeType
    End If
  End If
End If

End Function

Function GetRptDateNew(AYear As Variant, AQ As Variant) As String
    Dim TempYear As String
    Dim TempDate As String
    If TypeName(AYear) = "String" Then
        TempYear = AYear
    ElseIf TypeName(AYear) = "Range" Then
        If AYear.count = 1 Then
            TempYear = AYear.Text
        Else
          GetRptDateNew = ""
        End If
    End If
    
    If TypeName(AQ) = "String" Then
        TempDate = AQ
    ElseIf TypeName(AQ) = "Range" Then
        If AYear.count = 1 Then
            TempDate = AQ.Text
        Else
          GetRptDateNew = ""
        End If
    End If
    If TempYear = "" Or TempDate = "" Then
        GetRptDateNew = ""
    Else

        If TempDate = "一季报" Or TempDate = "第一季度" Then
            GetRptDateNew = TempYear + "-03-31"
        ElseIf TempDate = "中报" Or TempDate = "第二季度" Then
            GetRptDateNew = TempYear + "-06-30"
        ElseIf TempDate = "三季报" Or TempDate = "第三季度" Then
            GetRptDateNew = TempYear + "-09-30"
        ElseIf TempDate = "年报" Or TempDate = "第四季度" Then
            GetRptDateNew = TempYear + "-12-31"
        Else
            GetRptDateNew = ""
        End If
    End If

End Function

Function GetRptDateNew2(AYear As Variant, AQ As Long) As String
    Dim TempYear As String
    Dim TempDate As String
    If TypeName(AYear) = "String" Then
        TempYear = AYear
    ElseIf TypeName(AYear) = "Range" Then
        If AYear.count = 1 Then
            TempYear = AYear.Text
        Else
          GetRptDateNew2 = ""
        End If
    End If
    
    If TempYear = "" Then
        GetRptDateNew2 = ""
    Else

        If AQ = 0 Then
            GetRptDateNew2 = TempYear + "-03-31"
        ElseIf AQ = 1 Then
            GetRptDateNew2 = TempYear + "-06-30"
        ElseIf AQ = 2 Then
            GetRptDateNew2 = TempYear + "-09-30"
        ElseIf AQ = 3 Then
            GetRptDateNew2 = TempYear + "-12-31"
        Else
            GetRptDateNew2 = ""
        End If
    End If

End Function

Function EDB()
    Dim cell As Range
    Set cell = Application.Caller
    
On Error GoTo Handler
    Dim str As String
    str = cell.Comment.Text
    EDB = WindEDB(str)
    Exit Function
Handler:
    EDB = WindEDB("")
End Function

Function Date2Year(ADate As Variant) As String
    Date2Year = Left(Format(GetValidDate(ADate), "yyyymmdd"), 4)
End Function

Function Date2MMDD(ADate As Variant) As String
    Date2MMDD = Right(Format(GetValidDate(ADate), "yyyymmdd"), 4)
End Function


Function Date2RptType(ADate As Variant) As Integer
    Dim DateStr As String
    DateStr = Mid(Format(GetValidDate(ADate), "yyyymmdd"), 5, 4)
    
    If DateStr = "0331" Then
        Date2RptType = 1
    ElseIf DateStr = "0630" Then
        Date2RptType = 2
    ElseIf DateStr = "0930" Then
        Date2RptType = 3
    ElseIf DateStr = "1231" Then
        Date2RptType = 4
    Else
        Date2RptType = 0
    End If
End Function

Function ComType2ComName(ComType As Integer) As String
    
    Select Case ComType
       Case 1
                ItemStr = "申银万国证券"
       Case 2
                ItemStr = "国泰君安证券"
       Case 3
                ItemStr = "中银国际证券"
       Case 4
                ItemStr = "国信证券"
       Case 5
                ItemStr = "海通证券"
       Case 6
                ItemStr = "招商证券"
       Case 7
                ItemStr = "光大证券"
       Case 8
                ItemStr = "中信证券"
       Case 9
                ItemStr = "国金证券"
       Case 10
                ItemStr = "兴业证券"
       Case 11
                ItemStr = "东方证券"
       Case 12
                ItemStr = "长江证券"
       Case 13
                ItemStr = "华泰证券"
       Case 14
                ItemStr = "平安证券"
       Case 15
                ItemStr = "中信建投证券"
       Case 16
                ItemStr = "中投证券"
       Case 17
                ItemStr = "中国银河证券"
       Case 18
                ItemStr = "上海证券"
       Case 19
                ItemStr = "西南证券"
       Case 21
                ItemStr = "华泰联合证券"
       Case 22
                ItemStr = "宏源证券"
       Case 23
                ItemStr = "新疆证券"
       Case 24
                ItemStr = "东海证券"
       Case 25
                ItemStr = "江南证券"
       Case 26
                ItemStr = "长城证券"
       Case 27
                ItemStr = "广发证券"
       Case 28
                ItemStr = "世纪证券"
       Case 29
                ItemStr = "华西证券"
       Case 30
                ItemStr = "国元证券"
       Case 31
                ItemStr = "渤海证券"
       Case 32
                ItemStr = "爱建证券"
       Case 33
                ItemStr = "安信证券"
       Case 34
                ItemStr = "财富证券"
       Case 35
                ItemStr = "大通证券"
       Case 36
                ItemStr = "大同证券"
       Case 37
                ItemStr = "德邦证券"
       Case 38
                ItemStr = "东北证券"
       Case 39
                ItemStr = "东莞证券"
       Case 40
                ItemStr = "东吴证券"
       Case 41
                ItemStr = "东兴证券"
       Case 42
                ItemStr = "方正证券"
       Case 43
                ItemStr = "广州证券"
       Case 44
                ItemStr = "国都证券"
       Case 45
                ItemStr = "国海证券"
       Case 46
                ItemStr = "国联证券"
       Case 47
                ItemStr = "国盛证券"
       Case 48
                ItemStr = "恒泰证券"
       Case 49
                ItemStr = "华安证券"
       Case 50
                ItemStr = "华创证券"
       Case 51
                ItemStr = "华林证券"
       Case 52
                ItemStr = "华融证券"
       Case 53
                ItemStr = "江海证券"
       Case 54
                ItemStr = "金元证券"
       Case 55
                ItemStr = "民生证券"
       Case 56
                ItemStr = "南京证券"
       Case 57
                ItemStr = "齐鲁证券"
       Case 58
                ItemStr = "日信证券"
       Case 59
                ItemStr = "瑞信方正证券"
       Case 60
                ItemStr = "瑞银证券"
       Case 61
                ItemStr = "山西证券"
       Case 62
                ItemStr = "万联证券"
       Case 63
                ItemStr = "湘财证券"
       Case 64
                ItemStr = "新时代证券"
       Case 65
                ItemStr = "信达证券"
       Case 66
                ItemStr = "英大证券"
       Case 67
                ItemStr = "浙商证券"
       Case 68
                ItemStr = "中信万通证券"
       Case 69
                ItemStr = "中邮证券"
       Case 70
                ItemStr = "中原证券"
       Case 71
                ItemStr = "中金证券"
       Case 72
                ItemStr = "德意志银行"
       Case 73
                ItemStr = "第一创业"
       Case 74
                ItemStr = "高华证券"
       Case 75
                ItemStr = "华宝证券"
       Case 76
                ItemStr = "华龙证券"
       Case 77
                ItemStr = "凯基证券"
       Case 78
                ItemStr = "里昂证券"
       Case 79
                ItemStr = "联合证券"
       Case 80
                ItemStr = "民族证券"
       Case 81
                ItemStr = "摩根大通"
       Case 82
                ItemStr = "群益证券"
       Case 83
                ItemStr = "太平洋证券"
       Case 84
                ItemStr = "远东证券"
       Case 85
                ItemStr = "中航证券"
    End Select

    ComType2ComName = ItemStr
    
End Function

Function ConvIndtype(IndType As Integer) As Integer
    Select Case IndType
       Case 1
                ItemStr = 13
       Case 2
                ItemStr = 1
       Case 3
                ItemStr = 22
       Case 4
                ItemStr = 18
       Case 5
                ItemStr = 6
       Case 6
                ItemStr = 12
       Case 7
                ItemStr = 21
       Case 8
                ItemStr = 17
       Case 9
                ItemStr = 4
       Case 10
                ItemStr = 11
       Case 11
                ItemStr = 7
       Case 12
                ItemStr = 20
       Case 13
                ItemStr = 15
       Case 14
                ItemStr = 3
       Case 15
                ItemStr = 8
       Case 16
                ItemStr = 9
       Case 17
                ItemStr = 19
       Case 18
                ItemStr = 14
       Case 19
                ItemStr = 10
       Case 20
                ItemStr = 5
       Case 21
                ItemStr = 16
       Case 22
                ItemStr = 2
       Case 23
                ItemStr = 23
    End Select

    ConvIndtype = ItemStr
    
End Function

' 支持WindCode的数组操作
Function WindCodeVals(WindCode As Variant, CodeType As String) As Variant
On Error Resume Next
Dim codes As Variant
Dim CellCount As Long

  If TypeName(WindCode) = "Range" Then
    CellCount = WindCode.count
    
    If CellCount = 1 Then
        WindCodeVals = GetValidCode(Trim(WindCode(1)), CodeType)
    Else
        ReDim codes(1 To CellCount)
        
        For i = 1 To CellCount
          codes(i) = GetValidCode(Trim(WindCode(i)), CodeType)
        Next i
        WindCodeVals = codes
    End If
  Else
    If TypeName(WindCode) = "String" Then
      WindCodeVals = GetValidCode(Trim(WindCode), CodeType)
          WindCodeVals = Left(WindCodeVals, 50)
    Else
      If TypeName(WindCode) = "Integer" Then
        WindCodeVals = GetValidCode(WindCode, CodeType)
      Else
        If TypeName(WindCode) = "Double" Then
          WindCodeVals = GetValidCode(WindCode, CodeType)
        Else
          WindCodeVals = WindCode
        End If
      End If
    End If
  End If
End Function

Function WindCodeXY(WindCode As Variant) As Variant
    
  WindCodeXY = 1
    
  If TypeName(WindCode) = "Range" Then
    If WindCode.Columns.count = 1 Then
      WindCodeXY = 2
    Else
      WindCodeXY = 1
    End If
  Else
    WindCodeXY = 1
  End If

End Function

'取正确格式的日期
Function GetValidDate(Optional DatePara As Variant, Optional ADefDate As Variant) As Variant
On Error Resume Next
Dim s As String
Dim LDate As Date

  GetValidDate = -1
  
  If (IsMissing(ADefDate) Or IsEmpty(ADefDate) Or IsNull(ADefDate)) Then
    LDate = Date
  Else
    LDate = ADefDate
  End If

  If (IsMissing(DatePara) Or IsEmpty(DatePara) Or IsNull(DatePara)) Then
      GetValidDate = LDate
  ElseIf IsDate(DatePara) Then
      GetValidDate = CDate(DatePara)
  ElseIf VarType(DatePara) = vbString Then
    If DatePara = "" Then
      GetValidDate = LDate
    ElseIf IsDate(Left(DatePara, 4) & "-" & Mid(DatePara, 5, 2) & "-" & Mid(DatePara, 7, 2)) Then
      GetValidDate = CDate(Left(DatePara, 4) & "-" & Mid(DatePara, 5, 2) & "-" & Mid(DatePara, 7, 2))
    ElseIf IsNumeric(Right(DatePara, 4)) Then
      GetValidDate = DatePara
    Else
      GetValidDate = Null
    End If
  ElseIf VarType(DatePara) = vbDouble Then
    s = CStr(DatePara)
    If IsDate(Left(s, 4) & "-" & Mid(s, 5, 2) & "-" & Mid(s, 7, 2)) Then
      GetValidDate = CDate(Left(s, 4) & "-" & Mid(s, 5, 2) & "-" & Mid(s, 7, 2))
    Else
      GetValidDate = CDate(DatePara)
    End If
  End If
End Function

'取正确格式的日期new(不进行当前日期的填充直接发送空值)
Function GetValidDate_New(Optional DatePara As Variant, Optional ADefDate As Variant) As Variant
On Error Resume Next
Dim s As String
Dim LDate As Date

  GetValidDate_New = -1
  
  If (IsMissing(ADefDate) Or IsEmpty(ADefDate) Or IsNull(ADefDate)) Then
    LDate = Date
  Else
    LDate = ADefDate
  End If

  If (IsMissing(DatePara) Or IsEmpty(DatePara) Or IsNull(DatePara)) Then
      GetValidDate_New = ""
  ElseIf IsDate(DatePara) Then
'    If DateValue(DatePara) <= DateValue("1900-1-1") Then
'      GetValidDate = Date
'    Else
      GetValidDate_New = CDate(DatePara)
'    End If
  ElseIf VarType(DatePara) = vbString Then
    If DatePara = "" Then
      GetValidDate_New = ""
    ElseIf IsDate(Left(DatePara, 4) & "-" & Mid(DatePara, 5, 2) & "-" & Mid(DatePara, 7, 2)) Then
      GetValidDate_New = CDate(Left(DatePara, 4) & "-" & Mid(DatePara, 5, 2) & "-" & Mid(DatePara, 7, 2))
    End If
  ElseIf VarType(DatePara) = vbDouble Then
    s = CStr(DatePara)
    If IsDate(Left(s, 4) & "-" & Mid(s, 5, 2) & "-" & Mid(s, 7, 2)) Then
      GetValidDate_New = CDate(Left(s, 4) & "-" & Mid(s, 5, 2) & "-" & Mid(s, 7, 2))
    Else
      GetValidDate_New = CDate(DatePara)
    End If
  End If
End Function

'取正确的double数据值
Function GetValidDBL(Optional ParaValue As Variant, Optional ADefValue As Variant) As Double
On Error Resume Next
Dim lValue As Double

  If (IsMissing(ParaValue) Or IsEmpty(ParaValue) Or IsNull(ParaValue)) Then
    lValue = CDbl(ADefValue)
  Else
    lValue = CDbl(ParaValue)
  End If
  GetValidDBL = lValue

End Function

Function GetValidDBLStr(Optional ParaValue As Variant, Optional ADefValue As Variant) As String
    GetValidDBLStr = CStr(GetValidDBL(ParaValue, ADefValue))
End Function

'取正确格式的日期，若为空，则根据值在当前日期后推几日
Function GetValidAfterDate(Optional DatePara As Variant, Optional AFDay As Integer = 7) As Date
On Error Resume Next
Dim s As String

  If (IsMissing(DatePara) Or IsEmpty(DatePara) Or IsNull(DatePara)) Then
      GetValidAfterDate = Date + AFDay
  ElseIf IsDate(DatePara) Then
'    If DateValue(DatePara) <= DateValue("1900-1-1") Then
'      GetValidDate = Date
'    Else
      GetValidAfterDate = DatePara
'    End If
  ElseIf VarType(DatePara) = vbString Then
    If DatePara = "" Then
      GetValidAfterDate = Date + AFDay
    ElseIf IsDate(Left(DatePara, 4) & "-" & Mid(DatePara, 5, 2) & "-" & Mid(DatePara, 7, 2)) Then
      GetValidAfterDate = CDate(Left(DatePara, 4) & "-" & Mid(DatePara, 5, 2) & "-" & Mid(DatePara, 7, 2))
    End If
  ElseIf VarType(DatePara) = vbDouble Then
    s = CStr(DatePara)
    If IsDate(Left(s, 4) & "-" & Mid(s, 5, 2) & "-" & Mid(s, 7, 2)) Then
      GetValidAfterDate = CDate(Left(s, 4) & "-" & Mid(s, 5, 2) & "-" & Mid(s, 7, 2))
    Else
      GetValidAfterDate = CDate(DatePara)
    End If
  End If
End Function

'取年份，无参数则取当前年
Function GetYear(Optional YearValue As Integer) As Integer
    If (IsMissing(YearValue) Or IsEmpty(YearValue) Or IsNull(YearValue)) Then
      GetYear = Year(Date)
    ElseIf YearValue = 0 Then
      GetYear = Year(Date)
    Else
      GetYear = YearValue
    End If
End Function

Function GetParaStr(param As Variant) As String
Dim i As Integer
Dim j As Integer
Dim str As String
Dim MyRange As Range
Dim TmpRange As Range

If TypeName(param) = "String" Then
  GetParaStr = param
End If

If TypeName(param) = "Range" Then
  Set MyRange = param
  str = "["
  
  For i = 1 To MyRange.Rows.count
    For j = 1 To MyRange.Columns.count
      Set TmpRange = MyRange.Cells(i, j)
      str = str & TmpRange.Value & ","
    Next j
  Next i
  str = Left(str, Len(str) - 1)
  GetParaStr = str & "]"
  End If

End Function

''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'日期计算函数，根据原始日期、数值和间隔来计算，Type_ 0，1，2分别对应计算出的当日，初和末
Function S_Cal_Date(ADate As Variant, Optional N_ As Integer = 0, Optional PERIOD_ As String = "w", Optional TYPE_ As Integer = 0) As Date
  Dim LDate As Date
  Dim LIntDate As Date
  Dim LPeriod As String
  
  LDate = GetValidDate(ADate)
  If N_ = -1 And LCase(PERIOD_) = "s" And TYPE_ = 2 Then
    S_Cal_Date = DateSerial(Year(LDate), 6, 30)
  Else
    Select Case LCase(PERIOD_)
      Case "w"
               LPeriod = "ww"
      Case "m"
               LPeriod = "m"
      Case "q"
               LPeriod = "q"
      Case "y"
               LPeriod = "YYYY"
      Case "d"
               LPeriod = "d"
    End Select
    
    LIntDate = DateAdd(LPeriod, N_, LDate)
    
    If TYPE_ = 0 Then
      S_Cal_Date = LIntDate
    ElseIf TYPE_ = 1 Then
      If LCase(PERIOD_) = "w" Then
        S_Cal_Date = DateAdd("d", -(Weekday(LIntDate) - 2), LIntDate)
      ElseIf LCase(PERIOD_) = "m" Then
        S_Cal_Date = DateSerial(Year(LIntDate), Month(LIntDate), 1)
      ElseIf LCase(PERIOD_) = "y" Then
        S_Cal_Date = DateSerial(Year(LIntDate), 1, 1)
      End If
    ElseIf TYPE_ = 2 Then
      If LCase(PERIOD_) = "w" Then
        S_Cal_Date = DateAdd("d", 6 - Weekday(LIntDate), LIntDate)
      ElseIf LCase(PERIOD_) = "m" Then
        S_Cal_Date = DateAdd("m", 1, DateSerial(Year(LIntDate), Month(LIntDate), 1)) - 1
      ElseIf LCase(PERIOD_) = "y" Then
        S_Cal_Date = DateSerial(Year(LIntDate), 12, 31)
      End If
    End If
  End If
    
End Function

'报告期函数，年份参数、季度参数
Function S_Report_Date(Optional N_ As Integer = 0, Optional TYPE_ As Integer = 4) As Date
  Dim LYear As Integer
  
  LYear = Year(Now()) + N_
  Select Case TYPE_
      Case 1
             S_Report_Date = DateSerial(LYear, 3, 31)
      Case 2
             S_Report_Date = DateSerial(LYear, 6, 30)
      Case 3
             S_Report_Date = DateSerial(LYear, 9, 30)
      Case 4
             S_Report_Date = DateSerial(LYear, 12, 31)
  End Select

End Function

''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'----------HisQuote，C++中处理18个参数，本函数用来做兼容的
Function HisQuote(WINDCODE_ As Variant, IndexList_ As Variant, Optional TimeType_ As String = "1", Optional StartTime_ As Variant, _
    Optional EndTime_ As Variant, Optional PeriValue_ As Integer = -1, Optional PeriType_ As String = "M", _
    Optional ExportType_ As Integer = 1, Optional CodeType_ As Integer = 2, Optional DisDateType_ As Integer = 1, _
    Optional DateAsc_ As Integer = 1, Optional IndexInRow_ As Integer = 1, Optional IsParam_ As Integer = 1, _
    Optional IndexPeri_ As Integer = 1, Optional QuanType_ As Integer = 1, Optional PriceType_ As Integer = 1, _
    Optional ToPoint_ As String, Optional outDate As Integer = 3) As Variant
  Dim ValArray(17) As Variant
  ValArray(0) = GetParaStr(WINDCODE_)
  ValArray(1) = GetParaStr(IndexList_)
  ValArray(2) = TimeType_
  ValArray(3) = GetParaStrEx(StartTime_)
  ValArray(4) = GetParaStrEx(EndTime_)
  ValArray(5) = PeriValue_
  ValArray(6) = PeriType_
  ValArray(7) = ExportType_
  ValArray(8) = CodeType_
  ValArray(9) = DisDateType_
  ValArray(10) = DateAsc_
  ValArray(11) = IndexInRow_
  ValArray(12) = IsParam_
  ValArray(13) = IndexPeri_
  ValArray(14) = QuanType_
  ValArray(15) = PriceType_
  ValArray(16) = outDate
  ValArray(17) = ToPoint_
  
  HisQuote = WindHisQuote(ValArray)
End Function

Function WSD_HisQuote(WINDCODE_ As Variant, IndexList_ As Variant, Optional Param1 As String = "param1 = hello", Optional Param2 As String = "Param2 = hello", _
    Optional Param3 As String = "Param3 = hello", Optional Param4 As String = "Param4 = hello", Optional Param5 As String = "Param5 = hello" _
    , Optional Param6 As String = "Param6 = hello", Optional Param7 As String = "Param7 = hello", Optional Param8 As String = "Param8 = hello" _
    , Optional Param9 As String = "Param9 = hello", Optional Param10 As String = "Param10 = hello", Optional Param11 As String = "Param11 = hello" _
    , Optional Param12 As String = "Param12 = hello", Optional Param13 As String = "Param13 = hello", Optional Param14 As String = "Param14 = hello" _
    , Optional Param15 As String = "Param15 = hello", Optional Param16 As String = "Param16 = hello", Optional Param17 As String = "Param17 = hello" _
    , Optional Param18 As String = "Param18 = hello", Optional Param19 As String = "Param19 = hello", Optional Param20 As String = "Param20 = hello") As Variant

    Dim ValArray(21) As Variant
    ValArray(0) = GetParaStr(WINDCODE_)
    ValArray(1) = GetParaStr(IndexList_)
    ValArray(2) = Param1
    ValArray(3) = Param2
    ValArray(4) = Param3
    ValArray(5) = Param4
    ValArray(6) = Param5
    ValArray(7) = Param6
    ValArray(8) = Param7
    ValArray(9) = Param8
    ValArray(10) = Param9
    ValArray(11) = Param10
    ValArray(12) = Param11
    ValArray(13) = Param12
    ValArray(14) = Param13
    ValArray(15) = Param14
    ValArray(16) = Param15
    ValArray(17) = Param16
    ValArray(18) = Param17
    ValArray(19) = Param18
    ValArray(20) = Param19
    ValArray(21) = Param20
    WSD_HisQuote = WindWsd(ValArray)
End Function

Function WSI_OLD(WINDCODE_ As Variant, IndexList_ As Variant, Optional Paramset As Variant)
    Dim ValArray(3) As Variant
    Dim Subfunc As Long
    Subfunc = 1
    
    ValArray(0) = GetParaStr(WINDCODE_)
    ValArray(1) = GetParaStr(IndexList_)
    ValArray(2) = Paramset
    WSI_OLD = ""
End Function


Function WST_OLD(WINDCODE_ As Variant, IndexList_ As Variant, ParamArray Paramset())
    Dim ValArray(3) As Variant
    Dim Subfunc As Long
    Subfunc = 2
    
    ValArray(0) = GetParaStr(WINDCODE_)
    ValArray(1) = GetParaStr(IndexList_)
    ValArray(2) = Paramset
    WST_OLD = ""
End Function

Private Function GetTimeParamStr(RefDate_ As Variant) As Variant
    Dim TmpDate As Variant
    Dim RefCell As Range
    Dim res As String
    
    ' GetValidDate处理不了Range
    If TypeName(RefDate_) = "Range" Then
      Set RefCell = RefDate_.Cells(1, 1)
      If IsNull(RefCell.Value) Or IsEmpty(RefCell.Value) Then
        TmpDate = RefCell.Text
      Else
        TmpDate = RefCell.Value
      End If
    Else
      TmpDate = RefDate_
    End If

    If IsDate(TmpDate) Then
        res = Format(TmpDate, "YYYY-MM-DD HH:MM:SS")
    ElseIf VarType(TmpDate) = vbString Then
        ' 检查字符串是否符合日期时间格式
        If Len(TmpDate) = 19 And Mid(TmpDate, 5, 1) = "-" And Mid(TmpDate, 8, 1) = "-" And _
           Mid(TmpDate, 11, 1) = " " And Mid(TmpDate, 14, 1) = ":" And Mid(TmpDate, 17, 1) = ":" Then
            res = TmpDate
        Else
            res = ""
        End If
    Else
        res = ""
    End If
    
    GetTimeParamStr = res
End Function

Function WSI(WINDCODE_ As Variant, IndexList_ As Variant, StartDate_ As Variant, EndDate_ As Variant, ParamArray Args())
    Dim ValArray(4) As Variant
    Dim pos As Integer
    Dim val As String
    
    ValArray(0) = GetParaStrEx(WINDCODE_)
    ValArray(1) = GetParaStrEx(IndexList_)
    ValArray(2) = GetTimeParamStr(StartDate_)
    ValArray(3) = GetTimeParamStr(EndDate_)
    
    For pos = LBound(Args) To UBound(Args)
        val = val + Chr(7) + Args(pos)
    Next
    ValArray(4) = val
    
   WSI = WindWsx(1, ValArray)
End Function

Function WST(WINDCODE_ As Variant, IndexList_ As Variant, StartDate_ As Variant, EndDate_ As Variant, ParamArray Args())
    Dim ValArray(4) As Variant
    Dim pos As Integer
    Dim val As String

    ValArray(0) = GetParaStrEx(WINDCODE_)
    ValArray(1) = GetParaStrEx(IndexList_)
    ValArray(2) = GetTimeParamStr(StartDate_)
    ValArray(3) = GetTimeParamStr(EndDate_)
    
    For pos = LBound(Args) To UBound(Args)
        val = val + Chr(7) + Args(pos)
    Next
    ValArray(4) = val
    
    WST = WindWsx(2, ValArray)
End Function

Function IsHorizola(isHorizola_ As Variant) As Boolean
   Dim pos As Integer
   Dim temp As String
   temp = isHorizola_
   pos = Len(temp)
   If (isHorizola_ = "") Then
     IsHorizola = True
   Else
     If (Mid(temp, pos, 1) = "H") Then
        IsHorizola = True
     Else
         If (Mid(temp, pos, 1) = "h") Then
            IsHorizola = True
         End If
         IsHorizola = False
     End If
   End If
   
  
End Function

Function GetParamByKey(param_ As Variant, key_ As String) As Variant
Dim lenth As Integer
lenth = Len(key_)

 myType = TypeName(param_)
        If myType = "String" Then
            GetParamByKey = param_
        ElseIf myType = "Variant()" Then
            Dim i As Integer
            
            For i = LBound(param_, 1) To UBound(param_, 1)
                If UCase(Mid(param_(i), 1, lenth)) = UCase(key_) Then
                   GetParamByKey = param_(i)
                End If
            Next
           
        End If
End Function

Function WSD(WINDCODE_ As Variant, IndexList_ As Variant, StartDate_ As Variant, EndDate_ As Variant, ParamArray Paramset())
    Dim ValArray(4) As Variant
    Dim Subfunc As Long
    Dim WindCode As String
    Dim index As String
  
    WindCode = GetParaStrEx(WINDCODE_)
    index = GetParaStrEx(IndexList_)
    Subfunc = 3
    
    ValArray(0) = GetParaStr(WindCode)
    ValArray(1) = GetParaStr(index)
    ValArray(2) = GetDateParamStr(StartDate_)
    ValArray(3) = GetDateParamStr(EndDate_)
  
    ValArray(4) = Paramset
    WSD = WindWsx(Subfunc, ValArray)
End Function

Function WindChart(ChartType_ As String, WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, IndexList_ As Variant, Optional PARAMS_ As String, Optional SETTING_ As String, Optional TMPSETTING_ As String, Optional OTHER_ As String)
    Dim ValArray(9) As Variant
    Dim Subfunc As Long
    Dim WindCode As String
    Dim index As String
    Dim cell As Range
    Set cell = Application.Caller

    WindCode = GetParaStrEx(WINDCODE_)
    index = GetParaStrEx(IndexList_)
    Subfunc = 22
    
    ValArray(0) = ChartType_
    ValArray(1) = GetParaStr(WindCode)
    ValArray(2) = GetDateParamStr(StartDate_)
    ValArray(3) = GetDateParamStr(EndDate_)
    ValArray(4) = GetParaStr(index)
    ValArray(5) = PARAMS_
    ValArray(6) = SETTING_
    ValArray(7) = TMPSETTING_
    ValArray(8) = OTHER_
    If Not cell.Comment Is Nothing Then
        ValArray(9) = cell.Comment.Text
    End If
    WindChart = WindWsx(Subfunc, ValArray)
End Function

Function WPD(PRODUCTCODE_ As Variant, IndexList_ As Variant, ParamArray Paramset())
    Dim ValArray(3) As Variant
    Dim Subfunc As Long
    Dim ProductCode As String
    Dim index As String
  
    ProductCode = GetParaStrEx(PRODUCTCODE_)
    index = GetParaStrEx(IndexList_)
    Subfunc = 19
    
    ValArray(0) = GetParaStr(ProductCode)
    ValArray(1) = GetParaStr(index)
    ValArray(2) = Paramset
    WPD = WindWsx(Subfunc, ValArray)
End Function

Function WPS(PRODUCTCODE_ As Variant, IndexList_ As Variant, ParamArray Paramset())
    Dim ValArray(3) As Variant
    Dim Subfunc As Long
    Dim ProductCode As String
    Dim index As String
  
    ProductCode = GetParaStrEx(PRODUCTCODE_)
    index = GetParaStrEx(IndexList_)
    Subfunc = 20
    
    ValArray(0) = GetParaStr(ProductCode)
    ValArray(1) = GetParaStr(index)
    ValArray(2) = Paramset
    WPS = WindWsx(Subfunc, ValArray)
End Function

Function WSS(WINDCODE_ As Variant, IndexList_ As Variant, ParamArray Paramset())
    Dim ValArray(2) As Variant
    Dim Subfunc As Long
    Dim WindCode As String
    Dim index As String

    WindCode = GetParaStrEx(WINDCODE_)
    index = GetParaStrEx(IndexList_)
    Subfunc = 4
    
    ValArray(0) = GetParaStr(WindCode)
    ValArray(1) = GetParaStr(index)
    ValArray(2) = Paramset
    WSS = WindWsx(Subfunc, ValArray)
End Function

Function BBQ(WINDCODE_ As Variant, IndexList_ As Variant, ParamArray Paramset())
    Dim ValArray(2) As Variant
    Dim Subfunc As Long
    Dim WindCode As String
    Dim index As String

    WindCode = GetParaStrEx(WINDCODE_)
    index = GetParaStrEx(IndexList_)
    Subfunc = 21
    
    ValArray(0) = GetParaStr(WindCode)
    ValArray(1) = GetParaStr(index)
    ValArray(2) = Paramset
    BBQ = WindWsx(Subfunc, ValArray)
End Function

Function WSR(WINDCODE_ As Variant, IndexList_ As Variant, ParamArray Paramset())
    Dim ValArray(3) As Variant
    Dim Subfunc As Long
    Subfunc = 6
    
    ValArray(0) = GetParaStr(WINDCODE_)
    ValArray(1) = GetParaStr(IndexList_)
    ValArray(2) = Paramset
    WSR = WindWsx(Subfunc, ValArray)
End Function

Function WSV(WINDCODE_ As Variant, IndexList_ As Variant, ParamArray Paramset())
    Dim ValArray(3) As Variant
    Dim Subfunc As Long
    Subfunc = 7
    
    ValArray(0) = GetParaStr(WINDCODE_)
    ValArray(1) = GetParaStr(IndexList_)
    ValArray(2) = Paramset
    WSV = WindWsx(Subfunc, ValArray)
End Function

Function WEQS(WINDCODE_ As Variant, Optional IndexList_ As Variant = False, Optional Paramset As Variant = True, Optional RowCol As Variant = "")
    Dim ValArray(4) As Variant
    Dim Subfunc As Long
    Subfunc = 8
    
    ValArray(0) = GetParaStrEx(WINDCODE_)
    ValArray(1) = IndexList_
    ValArray(2) = RowCol
    ValArray(3) = Paramset
    WEQS = WindWsx(Subfunc, ValArray)
End Function

Private Function GetDateParamStr(RefDate_ As Variant) As Variant
    Dim TmpDate As Variant
    Dim RefCell As Range
    
    ' GetValidDate处理不了Range
    If TypeName(RefDate_) = "Range" Then
      Set RefCell = RefDate_.Cells(1, 1)
      If IsNull(RefCell.Value) Or IsEmpty(RefCell.Value) Then
        TmpDate = RefCell.Text
      Else
        TmpDate = RefCell.Value
      End If
    Else
      TmpDate = RefDate_
    End If

    res = Format(GetValidDate(TmpDate), "YYYY-MM-DD")
    ' 非日期类型,比如-1D
    If res = "" Then
        res = TmpDate
    End If
    GetDateParamStr = res
End Function

Function TDays(StartDate_ As Variant, EndDate_ As Variant, ParamArray Paramset())
    Dim ValArray(3) As Variant
    Dim Subfunc As Long
    Subfunc = 9
    
    ValArray(0) = GetDateParamStr(StartDate_)
    ValArray(1) = GetDateParamStr(EndDate_)
    
    Dim hasValue As Boolean
    hasValue = False
    
    Dim index As Integer
    index = 0
    For Each param In Paramset
        hasValue = True
        If TypeName(param) <> "String" Then
            param = CStr(param)
            Paramset(index) = param
            index = index + 1
        End If
    Next
    
    If hasValue = True Then
        ValArray(2) = Paramset
    Else
        Dim tmpArray(0) As Variant
        ValArray(2) = tmpArray
    End If
   
    TDays = WindWsx(Subfunc, ValArray)
End Function

Function TDaysOffset(RefDate_ As Variant, ParamArray Paramset())
    Dim ValArray(2) As Variant
    Dim Subfunc As Long
    
    Subfunc = 10
    
    ValArray(0) = GetDateParamStr(RefDate_)
    Dim hasValue As Boolean
    hasValue = False
    
    Dim index As Integer
    index = 0
    For Each param In Paramset
        hasValue = True
        If TypeName(param) <> "String" Then
            param = CStr(param)
            Paramset(index) = param
        End If
        index = index + 1
    Next
    
    If hasValue Then
        ValArray(1) = Paramset
    Else
        Dim tmpArray(0) As Variant
        ValArray(1) = tmpArray
    End If
    
    TDaysOffset = WindWsx(Subfunc, ValArray)
End Function

Function TDaysCount(StartDate_ As Variant, EndDate_ As Variant, ParamArray Paramset())
    Dim ValArray(3) As Variant
    Dim Subfunc As Long
    Subfunc = 11
    
    ValArray(0) = GetDateParamStr(StartDate_)
    
    ValArray(1) = GetDateParamStr(EndDate_)
    If ValArray(1) = "" Then
        ValArray(1) = GetValidDate_New(EndDate_)
        If TypeName(ValArray(1)) <> "String" Then
            ValArray(1) = CStr(ValArray(1))
        End If
    End If
    
    Dim hasValue As Boolean
    hasValue = False
    
    Dim index As Integer
    index = 0
    For Each param In Paramset
        hasValue = True
        If TypeName(param) <> "String" Then
            param = CStr(param)
            Paramset(index) = param
            index = index + 1
        End If
    Next
    
    If hasValue Then
        ValArray(2) = Paramset
    Else
        Dim tmpArray(0) As Variant
        ValArray(2) = tmpArray
    End If
    
    TDaysCount = WindWsx(Subfunc, ValArray)
End Function

Function PePbBands(WINDCODE_ As Variant, ParamArray Paramset())
    Dim ValArray(2) As Variant
    Dim Subfunc As Long
    Subfunc = 12
    
    ValArray(0) = GetParaStr(WINDCODE_)
    ValArray(1) = Paramset
    PePbBands = WindWsx(Subfunc, ValArray)
End Function
Function PePbBandsGlobal(WINDCODE_ As Variant, ParamArray Paramset())
    Dim ValArray(2) As Variant
    Dim Subfunc As Long
    Subfunc = 18
    
    ValArray(0) = GetParaStr(WINDCODE_)
    ValArray(1) = Paramset
    PePbBandsGlobal = WindWsx(Subfunc, ValArray)
End Function

Function WSET(VIEWNAME_ As Variant, ParamArray Paramset())
    Dim ValArray(2) As Variant
    Dim Subfunc As Long
    Subfunc = 15
    
    ValArray(0) = GetParaStr(VIEWNAME_)
    ValArray(1) = Paramset
    WSET = WindWsx(Subfunc, ValArray)
End Function

Function ConcatenateRange(ByVal cellRange As Range, Optional ByVal Separator As String)
    FirstCell = True
    myRangeValues = cellRange.Value
    For Each theCell In myRangeValues
        If FirstCell Then
            ConcatenateRange = theCell
        Else
            ConcatenateRange = ConcatenateRange & Separator & theCell
        End If
        FirstCell = False
    Next
End Function

Function WPF(ProductName_ As Variant, VIEWNAME_ As Variant, ParamArray Paramset())
    Dim ValArray(3) As Variant
    Dim Subfunc As Long
    Subfunc = 16
    
    ValArray(0) = GetParaStr(ProductName_)
    ValArray(1) = GetParaStr(VIEWNAME_)
    ValArray(2) = Paramset
    WPF = WindWsx(Subfunc, ValArray)
End Function

Function WChart(ChartType_ As String, DataSource_ As Range, Optional SignalSource_ As Range, Optional WindowSize_ As Integer = 50)
    WChart = "Wind资讯"
    
    Set FormulaSheet = Application.ThisCell.Worksheet
    Row = Application.ThisCell.Row
    col = Application.ThisCell.Column
       
    chart_num = chart_num + 1
    
    Set wchartExeObj = New CWchartExec
    Call wchartExeObj.setPara(chart_num, FormulaSheet, Row, col, ChartType_, DataSource_, SignalSource_, WindowSize_)
    Set wchartExeObj.sht = ActiveSheet
End Function

Function WAAO(VIEWNAME_ As Variant, ParamArray Paramset())
    Dim ValArray(2) As Variant
    Dim Subfunc As Long
    Subfunc = 23
    
    ValArray(0) = GetParaStr(VIEWNAME_)
    ValArray(1) = Paramset
    WAAO = WindWsx(Subfunc, ValArray)
End Function

'取前推的最近交易日,TD
Function TD(Optional DEALDATE_ As Variant) As Variant
  TD = TD_(GetValidDate(DEALDATE_))
End Function


Function WFR(WINDCODE_ As Variant, IndexList_ As Variant, ParamArray Paramset())
    Dim ValArray(2) As Variant
    Dim Subfunc As Long
    Dim WindCode As String
    Dim index As String
  
    WindCode = GetParaStrEx(WINDCODE_)
    index = GetParaStrEx(IndexList_)
    Subfunc = 17
    
    ValArray(0) = GetParaStr(WindCode)
    ValArray(1) = GetParaStr(index)
    ValArray(2) = Paramset
    
    WFR = WindWsx(Subfunc, ValArray)
End Function

'BCHZ 函数

Function WindContribute(OrgName As Variant, DataSource As Variant, SectorID As Variant, Value As Variant, Options As Variant) As Variant

  Dim tem As Variant
  tem = WindBCHZFunc(VariantToString(OrgName), VariantToString(DataSource), VariantToString(SectorID), VariantToString(Value), VariantToString(Options))
  
  If InStr(tem, "#") <> 0 Then
    WindContribute = tem
  Else
    WindContribute = VariantToDouble(Value)
  End If
  
End Function



Function VariantToString(Src As Variant)
    Dim s As String
    
    s = CStr(Src)
    VariantToString = s
    
End Function

Function VariantToDouble(Src As Variant)
    Dim s As Double
    
    s = CDbl(Src)
    VariantToDouble = s
    
End Function

'-----------------------------------------------------------------------

'限售A股(明细),S_Share_RestrictedA_Detailed
Function S_Share_RestrictedA_Detailed(WINDCODE_ As Variant, Optional DEALDATE_ As Variant, Optional TYPE_ As Integer = 1) As Variant
    Select Case TYPE_
        Case 1
            S_Share_RestrictedA_Detailed = WindFunc("s_share_rtd_state", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(DEALDATE_), Null, Null, Null, Null)
        Case 2
            S_Share_RestrictedA_Detailed = WindFunc("s_share_rtd_statejur", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(DEALDATE_), Null, Null, Null, Null)
        Case 3
            S_Share_RestrictedA_Detailed = WindFunc("s_share_rtd_domesjur", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(DEALDATE_), Null, Null, Null, Null)
        Case 4
            S_Share_RestrictedA_Detailed = WindFunc("s_share_rtd_inst", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(DEALDATE_), Null, Null, Null, Null)
        Case 5
            S_Share_RestrictedA_Detailed = WindFunc("s_share_rtd_domesnp", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(DEALDATE_), Null, Null, Null, Null)
        Case 6
            S_Share_RestrictedA_Detailed = WindFunc("s_share_rtd_frgnjur", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(DEALDATE_), Null, Null, Null, Null)
        Case 7
            S_Share_RestrictedA_Detailed = WindFunc("s_share_rtd_frgnnp", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(DEALDATE_), Null, Null, Null, Null)
    End Select
End Function

'市盈率(PE),S_Val_PE
Function S_Val_PE(WINDCODE_ As Variant, Optional DEALDATE_ As Variant, Optional TYPE_ As Integer = 1) As Variant
    Dim ItemStr As Integer
    
    Select Case TYPE_
        Case 1
                ItemStr = 10
        Case 2
                ItemStr = 9
        Case 3
                ItemStr = 11
        Case 4
                ItemStr = 2
        Case 5
                ItemStr = 7
        Case 6
                ItemStr = 3
        Case 7
                ItemStr = 4
        Case 8
                ItemStr = 5
        Case 9
                ItemStr = 8
    End Select
  S_Val_PE = WindFunc("S_Val_PE", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(DEALDATE_), ItemStr, Null, Null, Null)
End Function

'市净率(PB),S_Val_PB
Function S_Val_PB(WINDCODE_ As Variant, Optional DEALDATE_ As Variant, Optional TYPE_ As Integer = 1) As Variant
    Dim ItemStr As Integer
    Select Case TYPE_
        Case 1
                ItemStr = 10
        Case 2
                ItemStr = 9
        Case 3
                ItemStr = 11
        Case 4
                ItemStr = 2
        Case 5
                ItemStr = 3
        Case 6
                ItemStr = 4
        Case 7
                ItemStr = 5
        Case 8
                ItemStr = 8
    End Select
  
  S_Val_PB = WindFunc("S_Val_PB", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(DEALDATE_), ItemStr, Null, Null, Null)
End Function

'市现率(PCF),S_Val_PCF
Function S_Val_PCF(WINDCODE_ As Variant, Optional DEALDATE_ As Variant, Optional TYPE_ As Integer = 1) As Variant
    Dim ItemStr As Integer
    
    Select Case TYPE_
        Case 1
                ItemStr = 10
        Case 2
                ItemStr = 9
        Case 3
                ItemStr = 11
        Case 4
                ItemStr = 2
        Case 5
                ItemStr = 7
        Case 6
                ItemStr = 3
        Case 7
                ItemStr = 4
        Case 8
                ItemStr = 5
        Case 9
                ItemStr = 8
    End Select
  S_Val_PCF = WindFunc("S_Val_PCF", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(DEALDATE_), ItemStr, Null, Null, Null)
End Function

'市销率(PS),S_Val_PS
Function S_Val_PS(WINDCODE_ As Variant, Optional DEALDATE_ As Variant, Optional TYPE_ As Integer = 1) As Variant
    Dim ItemStr As Integer
    Select Case TYPE_
        Case 1
                ItemStr = 10
        Case 2
                ItemStr = 9
        Case 3
                ItemStr = 11
        Case 4
                ItemStr = 2
        Case 5
                ItemStr = 7
        Case 6
                ItemStr = 3
        Case 7
                ItemStr = 4
        Case 8
                ItemStr = 5
        Case 9
                ItemStr = 8
    End Select
  
  S_Val_PS = WindFunc("S_Val_PS", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(DEALDATE_), ItemStr, Null, Null, Null)
End Function

'平均收益率,S_Risk_AvgReturn
Function S_Risk_AvgReturn(WINDCODE_ As Variant, Optional DEALDATE_ As Variant, Optional TYPE_ As Integer = 1) As Variant
    Select Case TYPE_
        Case 1
            S_Risk_AvgReturn = WindFunc("s_risk_avgreturnr100", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(DEALDATE_), Null, Null, Null, Null)
        Case 2
            S_Risk_AvgReturn = WindFunc("s_risk_avgreturnr24", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(DEALDATE_), Null, Null, Null, Null)
        Case 3
            S_Risk_AvgReturn = WindFunc("s_risk_avgreturnr60", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(DEALDATE_), Null, Null, Null, Null)
    End Select
End Function

'年化波动率,S_Risk_Stdev
Function S_Risk_Stdev(WINDCODE_ As Variant, Optional DEALDATE_ As Variant, Optional TYPE_ As Integer = 1) As Variant
    Select Case TYPE_
        Case 1
            S_Risk_Stdev = WindFunc("S_Risk_Stdevr100", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(DEALDATE_), Null, Null, Null, Null)
        Case 2
            S_Risk_Stdev = WindFunc("s_risk_stdevr24", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(DEALDATE_), Null, Null, Null, Null)
        Case 3
            S_Risk_Stdev = WindFunc("s_risk_stdevr60", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(DEALDATE_), Null, Null, Null, Null)
    End Select
End Function

'Beta值,S_Risk_Beta
Function S_Risk_Beta(WINDCODE_ As Variant, Optional DEALDATE_ As Variant, Optional TYPE_ As Integer = 1) As Variant
    Select Case TYPE_
        Case 1
            S_Risk_Beta = WindFunc("s_risk_betar100", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(DEALDATE_), Null, Null, Null, Null)
        Case 2
            S_Risk_Beta = WindFunc("s_risk_betar24", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(DEALDATE_), Null, Null, Null, Null)
        Case 3
            S_Risk_Beta = WindFunc("s_risk_betar60", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(DEALDATE_), Null, Null, Null, Null)
    End Select
End Function

'股票/报表附注函数/银行专用指标函数,S_StmNote_Bank
Function S_StmNote_Bank(WINDCODE_ As Variant, ITEMSCODE_ As String, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
  Dim optionalParams As Variant
  Dim i As Long, lb As Long, ub As Long
  Dim newOptionalParams() As Variant
  Dim useOldWdf As Boolean
  optionalParams = Paramset
  useOldWdf = False

  On Error Resume Next
  lb = LBound(optionalParams)
  ub = UBound(optionalParams)
  If Err.Number = 0 Then
    If lb = ub Then
      If IsNumeric(optionalParams(lb)) Then
        If CDbl(optionalParams(lb)) >= 10 Then
          ' Only 1 optional arg and >=10 => old_wdf, do not prepend 1.
          useOldWdf = True
        Else
          ' Only 1 optional arg and <10 => prepend 1 and use new_wdf.
          ReDim newOptionalParams(lb To ub + 1)
          newOptionalParams(lb) = 1
          For i = lb To ub
            newOptionalParams(i + 1) = optionalParams(i)
          Next i
          optionalParams = newOptionalParams
        End If
      End If
    End If
  End If
  On Error GoTo 0

  If useOldWdf Then
    S_StmNote_Bank = WindFunc2("s_stmnote_bank_old_wdf", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), ITEMSCODE_, GetValidDate(REPORTDATE_), optionalParams, Null, Null)
  Else
    S_StmNote_Bank = WindFunc2("s_stmnote_bank", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), ITEMSCODE_, GetValidDate(REPORTDATE_), optionalParams, Null, Null)
  End If
End Function

'股票/报表附注函数/银行专用指标函数/银行贷款的五级分类指标,s_stmnote_bank_fiveclass
Function s_stmnote_bank_fiveclass(WINDCODE_ As Variant, ITEMSCODE_ As String, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
  Dim optionalParams As Variant
  Dim i As Long, lb As Long, ub As Long
  Dim newOptionalParams() As Variant
  Dim useOldWdf As Boolean
  optionalParams = Paramset
  useOldWdf = False

  On Error Resume Next
  lb = LBound(optionalParams)
  ub = UBound(optionalParams)
  If Err.Number = 0 Then
    If lb = ub Then
      If IsNumeric(optionalParams(lb)) Then
        If CDbl(optionalParams(lb)) >= 10 Then
          ' Only 1 optional arg and >=10 => old_wdf, do not prepend 1.
          useOldWdf = True
        Else
          ' Only 1 optional arg and <10 => prepend 1 and use new_wdf.
          ReDim newOptionalParams(lb To ub + 1)
          newOptionalParams(lb) = 1
          For i = lb To ub
            newOptionalParams(i + 1) = optionalParams(i)
          Next i
          optionalParams = newOptionalParams
        End If
      End If
    End If
  End If
  On Error GoTo 0

  If useOldWdf Then
    s_stmnote_bank_fiveclass = WindFunc2("s_stmnote_bank_old_wdf", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), ITEMSCODE_, GetValidDate(REPORTDATE_), optionalParams, Null, Null)
  Else
    s_stmnote_bank_fiveclass = WindFunc2("s_stmnote_bank_fiveclass", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), ITEMSCODE_, GetValidDate(REPORTDATE_), optionalParams, Null, Null)
  End If
End Function

'权益净利率(ROE),S_Ratio_ROE
Function S_Ratio_ROE(WINDCODE_ As Variant, REPORTDATE_ As Variant, Optional TYPE_ As Integer = 1) As Variant
    Select Case TYPE_
        Case 1
            S_Ratio_ROE = WindFunc("净资产收益率", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), 1, Null, Null, Null)
        Case 2
            S_Ratio_ROE = WindFunc("净资产收益率", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), 2, Null, Null, Null)
        Case 3
            S_Ratio_ROE = WindFunc("扣除非经常损益后的净资产收益率", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), 1, Null, Null, Null)
        Case 4
            S_Ratio_ROE = WindFunc("扣除非经常损益后的净资产收益率", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), 2, Null, Null, Null)
    End Select
End Function

'首发市盈率,S_IPO_PE
Function S_IPO_PE(WINDCODE_ As Variant, Optional TYPE_ As Integer = 1) As Variant
  Select Case TYPE_
    Case 1
        S_IPO_PE = WindFunc("s_ipo_DilutedPE", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), Null, Null, Null, Null, Null)
    Case 2
        S_IPO_PE = WindFunc("s_ipo_WeightedPE", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), Null, Null, Null, Null, Null)
  End Select
End Function

'增发市盈率,S_Fellow_PE
Function S_Fellow_PE(WINDCODE_ As Variant, RPTYEAR_ As Integer, Optional TYPE_ As Integer = 1) As Variant
  Select Case TYPE_
    Case 1
            S_Fellow_PE = WindFunc("s_fellow_dilutedpe", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), RPTYEAR_, Null, Null, Null, Null)
    Case 2
            S_Fellow_PE = WindFunc("s_fellow_WeightedPE", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), RPTYEAR_, Null, Null, Null, Null)
  End Select
End Function

'关联交易(新增),s_stmnote_Associated
Function s_stmnote_Associated(WINDCODE_ As Variant, ITEMSCODE_ As String, REPORTDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_Associated = WindFuncWithItem("s_stmnote_Associated", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), ITEMSCODE_, GetValidDate(REPORTDATE_))
    If VarType(s_stmnote_Associated) <> vbString Then
        s_stmnote_Associated = s_stmnote_Associated / UnitVal_
    End If
End Function

'剩余存续期,B_Anal_PTM
Function B_Anal_PTM(WINDCODE_ As Variant, Optional DEALDATE_ As Variant, Optional TYPE_ As Integer = 1) As Variant
  Select Case TYPE_
    Case 1
            B_Anal_PTM = WindFunc("B_ANAL_DAY", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_), Null, Null, Null, Null)
    Case 2
            B_Anal_PTM = WindFunc("B_ANAL_PTMYEAR", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_), Null, Null, Null, Null)
  End Select
End Function

'利率类型,CB_Clause_Interest
Function CB_Clause_Interest(WINDCODE_ As Variant, ITEMSCODE_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    Select Case ITEMSCODE_
      Case 1
          CB_Clause_Interest = WindFunc("CB_INFO_INTERESTTYPE", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
      Case 2
          CB_Clause_Interest = WindFunc("CB_INFO_INTERESTFREQUENCY", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
      Case 3
          CB_Clause_Interest = WindFunc("CB_CLAUSE_INTEREST_COMPENSATIONINTEREST", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
      Case Else
          CB_Clause_Interest = WindFunc2("CB_CLAUSE_INTEREST", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), ITEMSCODE_, optionalParams, Null, Null, Null)
    End Select
End Function

'转股条款,CB_Clause_Conversion
Function CB_Clause_Conversion(WINDCODE_ As Variant, ITEMSCODE_ As Integer) As Variant
    Select Case ITEMSCODE_
        Case 1
            CB_Clause_Conversion = WindFunc("CB_CLAUSE_CONVERSION_2_RELATIVESWAPSHAREMONTH", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
        Case 2
            CB_Clause_Conversion = WindFunc("CB_CLAUSE_CONVERSION_2_SWAPSHARESTARTDATE", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
        Case 3
            CB_Clause_Conversion = WindFunc("CB_CLAUSE_CONVERSION_2_SWAPSHAREENDDATE", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
        Case 4
            CB_Clause_Conversion = WindFunc("CB_CLAUSE_CONVERSION_2_FORCECONVERTDATE", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
        Case 5
            CB_Clause_Conversion = WindFunc("CB_CLAUSE_CONVERSION_2_FORCECONVERTPRICE", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
        Case 6
            CB_Clause_Conversion = WindFunc("CB_CLAUSE_CONVERSION_2_ISFORCED", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
        Case 7
            CB_Clause_Conversion = WindFunc("CB_CLAUSE_CONVERSION_2_CONVERSIONPROPORTION", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    End Select
End Function

'转股条款2,CB_Clause_Conversion_2
Function CB_Clause_Conversion_2(WINDCODE_ As Variant, ITEMSCODE_ As Integer, Optional DEALDATE_ As Variant) As Variant
    Select Case ITEMSCODE_
        Case 1
            CB_Clause_Conversion_2 = WindFunc("CB_CLAUSE_CONVERSION2_SWAPSHAREPRICE", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), GetValidDate(DEALDATE_), Null, Null, Null, Null)
        Case 2
            CB_Clause_Conversion_2 = WindFunc("CB_CLAUSE_CONVERSION2_CONVERSIONPROPORTION", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), GetValidDate(DEALDATE_), Null, Null, Null, Null)
        Case 3
            CB_Clause_Conversion_2 = WindFunc("CB_CLAUSE_CONVERSION2_BONDLOT", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), GetValidDate(DEALDATE_), Null, Null, Null, Null)
        Case 4
            CB_Clause_Conversion_2 = WindFunc("CB_CLAUSE_CONVERSION2_BONDPROPORTION", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), GetValidDate(DEALDATE_), Null, Null, Null, Null)
        Case 5
            CB_Clause_Conversion_2 = WindFunc("CB_CLAUSE_CONVERSION2_TOSHAREPRICEADJUSTITEM", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    End Select
End Function

'特别修正起始时间,CB_Clause_Reset
Function CB_Clause_Reset(WINDCODE_ As Variant, ITEMSCODE_ As Integer) As Variant
  Select Case ITEMSCODE_
    Case 1
        CB_Clause_Reset = WindFunc("CB_CLAUSE_RESET_RESETSTARTDATE", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    Case 2
        CB_Clause_Reset = WindFunc("CB_CLAUSE_RESET_RESETPERIODENDDATE", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    Case 3
        CB_Clause_Reset = WindFunc("CB_CLAUSE_RESET_RESETMAXTIMESPAN", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    Case 4
        CB_Clause_Reset = WindFunc("CB_CLAUSE_RESET_RESETTIMESPAN", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    Case 5
        CB_Clause_Reset = WindFunc("可转债.重设条款.触发比例", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    Case 6
        CB_Clause_Reset = WindFunc("CB_CLAUSE_RESET_RESETRANGE", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    Case 7
        CB_Clause_Reset = WindFunc("CB_CLAUSE_RESET_STOCKPRICELOWESTLIMIT", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    Case 8
        CB_Clause_Reset = WindFunc("CB_CLAUSE_RESET_RESETTIMESLIMIT", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    Case 9
        CB_Clause_Reset = WindFunc("CB_CLAUSE_RESET_ISEXITRESET", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    Case 10
        CB_Clause_Reset = WindFunc("CB_CLAUSE_RESET_REFERENCEPRICEISANVERAGE", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    Case 11
        CB_Clause_Reset = WindFunc("CB_CLAUSE_RESET_TIMEPOINTCLAUSE", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
  End Select
End Function

'相对赎回期,CB_Clause_CallOption
Function CB_Clause_CallOption(WINDCODE_ As Variant, ITEMSCODE_ As Integer) As Variant
    Select Case ITEMSCODE_
        Case 1
           CB_Clause_CallOption = WindFunc("CB_CLAUSE_CALLOPTION_RELATIVECALLOPTIONPERIOD", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
        Case 2
           CB_Clause_CallOption = WindFunc("CB_CLAUSE_CALLOPTION_REDEMPTIONTIMESPERYEAR", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
        Case 3
           CB_Clause_CallOption = WindFunc("CB_CLAUSE_CALLOPTION_CONDITIONALREDEEMSTARTDATE", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
        Case 4
           CB_Clause_CallOption = WindFunc("CB_CLAUSE_CALLOPTION_CONDITIONALREDEEMENDDATE", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
        Case 5
           CB_Clause_CallOption = WindFunc("CB_CLAUSE_CALLOPTION_REDEEMMAXSPAN", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
        Case 6
           CB_Clause_CallOption = WindFunc("CB_CLAUSE_CALLOPTION_REDEEMSPAN", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
        Case 7
           CB_Clause_CallOption = WindFunc("CB_CLAUSE_CALLOPTION_TRIGGERPROPORTION", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
        Case 8
           CB_Clause_CallOption = WindFunc("CB_CLAUSE_CALLOPTION_REDEMPTIONMEMO", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
        Case 9
           CB_Clause_CallOption = WindFunc("CB_CLAUSE_CALLOPTION_TIMEREDEMPTIONTIMES", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
        Case 10
           CB_Clause_CallOption = WindFunc("CB_CLAUSE_CALLOPTION_INTERESTDISPOSAL", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
        Case 11
           CB_Clause_CallOption = WindFunc("CB_CLAUSE_CALLOPTION_REDEEMITEM", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
        Case 12
           CB_Clause_CallOption = WindFunc("CB_CLAUSE_CALLOPTION_ISWITHTIMEREDEMPTIONCLAUSE", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
        Case 13
           CB_Clause_CallOption = WindFunc("CB_CLAUSE_CALLOPTION_REDEEMCLAUSE", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    End Select
End Function

'相对回售期,CB_Clause_PutOption
Function CB_Clause_PutOption(WINDCODE_ As Variant, ITEMSCODE_ As Integer) As Variant
  Select Case ITEMSCODE_
    Case 1
        CB_Clause_PutOption = WindFunc("CB_CLAUSE_PUTOPTION_PUTBACKPERIODOBS", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    Case 2
        CB_Clause_PutOption = WindFunc("CB_CLAUSE_PUTOPTION_CONDITIONALPUTBACKSTARTENDDATE", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    Case 3
        CB_Clause_PutOption = WindFunc("Cb_Clause_Putoption_Conditionalputbackenddate", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    Case 4
        CB_Clause_PutOption = WindFunc("CB_CLAUSE_PUTOPTION_PUTBACKTRIGGERMAXSPAN", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    Case 5
        CB_Clause_PutOption = WindFunc("CB_CLAUSE_PUTOPTION_PUTBACKTRIGGERSPAN", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    Case 6
        CB_Clause_PutOption = WindFunc("CB_CLAUSE_PUTOPTION_REDEEM_TRIGGERPROPORTION", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    Case 7
        CB_Clause_PutOption = WindFunc("cb_clause_putoption_resellingpriceexplaination", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    Case 8
        CB_Clause_PutOption = WindFunc("CB_CLAUSE_PUTOPTION_PUTBACKTIMESPERYEAR", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    Case 9
        CB_Clause_PutOption = WindFunc("CB_CLAUSE_PUTOPTION_PUTBACKPERIOD", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    Case 10
        CB_Clause_PutOption = WindFunc("CB_CLAUSE_PUTOPTION_PUTBACKSTARTDATE", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    Case 11
        CB_Clause_PutOption = WindFunc("CB_CLAUSE_PUTOPTION_PUTBACKENDDATE", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    Case 12
        CB_Clause_PutOption = WindFunc("CB_CLAUSE_PUTOPTION_PUTBACKPRICE", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    Case 13
        CB_Clause_PutOption = WindFunc("CB_CLAUSE_PUTOPTION_TIMEPUTBACKTIMES", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    Case 14
        CB_Clause_PutOption = WindFunc("CB_CLAUSE_PUTOPTION_INTERESTDISPOSING", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    Case 15
        CB_Clause_PutOption = WindFunc("CB_CLAUSE_PUTOPTION_TIMEPUTBACKCLAUSE", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    Case 16
        CB_Clause_PutOption = WindFunc("CB_CLAUSE_PUTOPTION_PUTBACKCLAUSE", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    Case 17
        CB_Clause_PutOption = WindFunc("CB_CLAUSE_PUTOPTION_SELLBACKITEM", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    Case 18
        CB_Clause_PutOption = WindFunc("CB_CLAUSE_PUTOPTION_ADDITIONALPRICEMEMO", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
    Case 19
        CB_Clause_PutOption = WindFunc("CB_CLAUSE_PUTOPTION_PUTBACKADDITIONALCONDITION", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), Null, Null, Null, Null, Null)
  End Select
End Function

'剩余期限,CB_Anal_PTM
Function CB_Anal_PTM(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    CB_Anal_PTM = WindFunc2("cb_anal_ptm", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "CB"), optionalParams, Null, Null, Null)
End Function

'剩余存续期,W_Info_PTM
Function W_Info_PTM(WINDCODE_ As Variant, Optional DEALDATE_ As Variant, Optional TYPE_ As Integer = 1) As Variant
  Select Case TYPE_
    Case 1
        W_Info_PTM = WindFunc("W_INFO_PTMDAY", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(DEALDATE_), Null, Null, Null, Null)
    Case 2
        W_Info_PTM = WindFunc("W_INFO_PTMYEAR", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(DEALDATE_), Null, Null, Null, Null)
  End Select
End Function

'股票投资市值(分行业),F_PRT_StockValue_Industry
Function F_PRT_StockValue_Industry(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim ItemStr As Integer
    Dim optionalParams As Variant
    optionalParams = Paramset
    Select Case TYPE_
        Case 1
                    ItemStr = 13
        Case 2
                    ItemStr = 1
        Case 3
                    ItemStr = 22
        Case 4
                    ItemStr = 18
        Case 5
                    ItemStr = 6
        Case 6
                    ItemStr = 12
        Case 7
                    ItemStr = 21
        Case 8
                    ItemStr = 17
        Case 9
                    ItemStr = 4
        Case 10
                    ItemStr = 11
        Case 11
                    ItemStr = 7
        Case 12
                    ItemStr = 20
        Case 13
                    ItemStr = 15
        Case 14
                    ItemStr = 3
        Case 15
                    ItemStr = 8
        Case 16
                    ItemStr = 9
        Case 17
                    ItemStr = 19
        Case 18
                    ItemStr = 14
        Case 19
                    ItemStr = 10
        Case 20
                    ItemStr = 5
        Case 21
                    ItemStr = 16
        Case 22
                    ItemStr = 2
        Case 23
                    ItemStr = 23
    End Select
    F_PRT_StockValue_Industry = WindFunc2("f_prt_stockvalue_industry", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), ItemStr, optionalParams, Null, Null)
End Function

'基金/报表函数/资产负债表,F_Stm_BS
Function F_Stm_BS(WINDCODE_ As Variant, ITEMSCODE_ As String, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
  Dim optionalParams As Variant
  optionalParams = Paramset
  F_Stm_BS = WindFuncItemDist("f_stm_bs", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), ITEMSCODE_, GetValidDate(REPORTDATE_), optionalParams, Null, Null)
End Function

Function IsDigit(char As String)
    If (Asc(char) > Asc(0) - 1 And Asc(char) < Asc(9) + 1) Then
        IsDigit = True
    Else
        IsDigit = False
    End If
End Function
    
Function IsLetter(char As String)
    If (Asc(char) > 64 And Asc(char) < 91) Or (Asc(char) > 96 And Asc(char) < 123) Then
        IsLetter = True
    Else
        IsLetter = False
    End If
End Function
    
Function CheckValidPos(pos As String)
    Dim n As Integer
    Dim rightStr As String, leftStr As String, char As String
    Trim (pos)
    n = Len(pos)
    
    For i = 1 To n
        If (Mid(pos, i, 1) = "$") Then
            rightStr = Mid(pos, i + 1, n - i)
            leftStr = Mid(pos, 1, i - 1)
            pos = leftStr + rightStr
            i = i - 1
        End If
    Next
            
    Dim flag As String
    n = Len(pos)
    For i = 1 To n
        flag = flag + "3"
    Next
   
    For i = 1 To n
        char = Mid(pos, i, 1)
        rightStr = Mid(flag, i + 1, n - i)
        leftStr = Mid(flag, 1, i - 1)
                
                
        If (IsLetter(char)) Then
            flag = leftStr + "1" + rightStr
        ElseIf (IsDigit(char)) Then
            flag = leftStr + "0" + rightStr
        Else
            CheckValidPos = False
            Exit Function
        End If
    Next
            
    Dim j As Integer
    j = InStr(1, flag, "0")
    If j < 1 Then
        CheckValidPos = False
        Exit Function
    End If
    For i = 1 To j - 1
        char = Mid(flag, i, 1)
        If char <> "1" Then
            CheckValidPos = False
            Exit Function
        End If
    Next
            
    For i = j To n - k
        char = Mid(flag, i, 1)
        If char <> 0 Then
            CheckValidPos = False
            Exit Function
        End If
    Next
            
    CheckValidPos = True
         
End Function
        
        
Function IsRangeParam(str As String)
    Dim n As Integer, index As Integer
        
    Trim (str)
    n = Len(str)
    index = InStr(1, str, ":")
    If (index < 3 And index > 0) Or index = n Then
        IsRangeParam = False
        Exit Function
    End If
        
    If index = 0 Then
        IsRangeParam = CheckValidPos(str)
    Else
        Dim str1 As String, str2 As String
        str1 = Mid(str, 1, index - 1)
        str2 = Mid(str, index + 1, n - index)
        IsRangeParam = CheckValidPos(str1) And CheckValidPos(str2)
            
    End If
End Function

Function GetNameByCitation(str As String)
    Dim name As String
    If IsRangeParam(str) Then
        myValue = Range(str)
        myType = TypeName(myValue)
        If myType = "String" Then
            name = myValue
        ElseIf myType = "Variant()" Then
            Dim i As Integer
            
            For i = LBound(myValue, 2) To UBound(myValue, 2)
                If i <> UBound(myValue, 2) Then
                    name = name + myValue(1, i) + ","
                Else
                    name = name + myValue(1, i)
                End If
            Next
           
        End If
        
        GetNameByCitation = name
    Else
        GetNameByCitation = str
    End If

End Function

Function GetNameByRow(str As String)
    Dim name As String
    If IsRangeParam(str) Then
        myValue = Range(str)
        myType = TypeName(myValue)
        If myType = "String" Then
            name = myValue
        ElseIf myType = "Variant()" Then
            Dim i As Integer
            
            For i = LBound(myValue, 1) To UBound(myValue, 1)
                If i <> UBound(myValue, 1) Then
                    name = name + myValue(i, 1) + ","
                Else
                    name = name + myValue(i, 1)
                End If
            Next
           
        End If
        
        GetNameByRow = name
    Else
        GetNameByRow = str
    End If

End Function

Function GetParaStrEx(param As Variant) As String
Dim i As Long
Dim j As Long
Dim str As String
Dim MyRange As Range
Dim TmpRange As Range

If TypeName(param) = "String" Then
  GetParaStrEx = param
End If

If TypeName(param) = "Range" Then
  Set MyRange = param
  For i = 1 To MyRange.Rows.count
    For j = 1 To MyRange.Columns.count
      Set TmpRange = MyRange.Cells(i, j)
      
      If IsNull(TmpRange.Value) Or IsEmpty(TmpRange.Value) Then
        str = str & TmpRange.Text & ","
      Else
        str = str & TmpRange.Value & ","
      End If
    Next j
  Next i
  str = Left(str, Len(str) - 1)
  GetParaStrEx = str
End If

End Function

'期货合约维持保证金 ,fut_info_mainmargin
Function fut_info_mainmargin(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_info_mainmargin = WindFunc2("fut_info_mainmargin", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'息税折旧摊销前利润(EBITDA),S_FinData_EBITDA
Function S_FinData_EBITDA(WINDCODE_ As Variant, REPORTDATE_ As Variant) As Variant
    'S_FinData_EBITDA = WindFunc("S_FinData_EBITDA", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), Null, Null, Null, Null)
    S_FinData_EBITDA = "Deprecated"
End Function

'每股收益(EPS),S_Ratio_EPS
Function S_Ratio_EPS(WINDCODE_ As Variant, REPORTDATE_ As Variant, Optional TYPE_ As Integer = 1) As Variant
    'S_Ratio_EPS = WindFunc("S_Ratio_EPS", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, Null, Null, Null)
    S_Ratio_EPS = "Deprecated"
End Function

'每股净资产(BPS),S_Ratio_BPS
Function S_Ratio_BPS(WINDCODE_ As Variant, REPORTDATE_ As Variant, Optional TYPE_ As Integer = 1) As Variant
    'S_Ratio_BPS = WindFunc("S_Ratio_BPS", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, Null, Null, Null)
    S_Ratio_BPS = "Deprecated"
End Function


