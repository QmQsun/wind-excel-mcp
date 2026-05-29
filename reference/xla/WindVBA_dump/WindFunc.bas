Attribute VB_Name = "WindFunc"
Private Windcom As Object
Private bIsCreated As Boolean



Public Function vba_start(Optional errMsg As Variant) As Long
    If Not vba_IsConnected() Then
        Set Windcom = CreateObject("WINDDATACOM.WindDataCOMCtrl.1")
    End If
    
    Dim ret As Long
    'ret = Windcom.start_vba(AddressOf WindDataHandler, 0)
    ret = Windcom.start_vba(0, 0)
    If ret = 0 Then
        bIsCreated = True
    Else
        bIsCreated = False
    End If
    errMsg = vba_getErrorMsg(ret)
    vba_start = ret
End Function

Public Sub vba_end(Optional flag As Long = 0)
    If vba_IsConnected() Then
        Call Windcom.vba_stop(flag)
        'Set Windcom = Nothing
        'bIsCreated = False
    End If
End Sub

Public Sub vba_setLanguage(Optional lang As String = ",")
    Windcom.setLanguage (CStr(lang))
End Sub

Public Function vba_getErrorMsg(errcode As Long) As String
    On Error Resume Next
    vba_getErrorMsg = Windcom.getErrorMsg(errcode, 1)
    If err.Number <> 0 Then
        vba_getErrorMsg = "Please call vba_start firstly!"
    End If
End Function
' Data Functions
Public Function vba_wses(WindCodes As Variant, Fields As Variant, StartDate As Variant, EndDate As Variant, Optional Options As Variant, _
                    Optional ResCodes As Variant, Optional ResFields As Variant, Optional ResDates As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_wses = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    vba_wses = Windcom.wses_syn(combineWindcodes(WindCodes), combineStrings(Fields), StartDate, EndDate, combineOptions(Options), ResCodes, ResFields, ResDates, errcode)
End Function
' Data Functions
Public Function vba_wsd(WindCodes As Variant, Fields As Variant, StartDate As Variant, EndDate As Variant, Optional Options As Variant, _
                    Optional ResCodes As Variant, Optional ResFields As Variant, Optional ResDates As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_wsd = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    vba_wsd = Windcom.wsd_syn(combineWindcodes(WindCodes), combineStrings(Fields), StartDate, EndDate, combineOptions(Options), ResCodes, ResFields, ResDates, errcode)
End Function
Public Function vba_wsee(WindCodes As Variant, Fields As Variant, Optional Options As Variant, _
                    Optional ResCodes As Variant, Optional ResFields As Variant, Optional ResDates As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_wsee = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    
    vba_wsee = Windcom.wsee_syn(combineWindcodes(WindCodes), combineStrings(Fields), combineOptions(Options), ResCodes, ResFields, ResDates, errcode)
End Function
Public Function vba_wsed(WindCodes As Variant, Fields As Variant, Optional Options As Variant, _
                    Optional ResCodes As Variant, Optional ResFields As Variant, Optional ResDates As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_wsed = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    
    vba_wsed = Windcom.wsed_syn(combineWindcodes(WindCodes), combineStrings(Fields), combineOptions(Options), ResCodes, ResFields, ResDates, errcode)
End Function
Public Function vba_wss(WindCodes As Variant, Fields As Variant, Optional Options As Variant, _
                    Optional ResCodes As Variant, Optional ResFields As Variant, Optional ResDates As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_wss = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    
    vba_wss = Windcom.wss_syn(combineWindcodes(WindCodes), combineStrings(Fields), combineOptions(Options), ResCodes, ResFields, ResDates, errcode)
End Function

Public Function vba_wsi(WindCodes As Variant, Fields As Variant, startTime As Variant, endTime As Variant, Optional Options As Variant, _
                    Optional ResCodes As Variant, Optional ResFields As Variant, Optional ResDates As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_wsi = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    vba_wsi = Windcom.wsi_syn(combineWindcodes(WindCodes), combineStrings(Fields), startTime, endTime, combineOptions(Options), ResCodes, ResFields, ResDates, errcode)
End Function

Public Function vba_wst(WindCodes As Variant, Fields As Variant, startTime As Variant, endTime As Variant, Optional Options As Variant, _
                    Optional ResCodes As Variant, Optional ResFields As Variant, Optional ResDates As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_wst = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    vba_wst = Windcom.wst_syn(combineWindcodes(WindCodes), combineStrings(Fields), startTime, endTime, combineOptions(Options), ResCodes, ResFields, ResDates, errcode)
End Function

Public Function vba_wsq(WindCodes As Variant, Fields As Variant, Optional Options As Variant, _
                    Optional ResCodes As Variant, Optional ResFields As Variant, Optional ResDates As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_wsq = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    vba_wsq = Windcom.wsq_syn(combineWindcodes(WindCodes), combineStrings(Fields), combineOptions(Options), ResCodes, ResFields, ResDates, errcode)
End Function

Public Function vba_tdq(WindCodes As Variant, Fields As Variant, Optional Options As Variant, _
                    Optional ResCodes As Variant, Optional ResFields As Variant, Optional ResDates As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_tdq = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    vba_tdq = Windcom.tdq_syn(combineWindcodes(WindCodes), combineStrings(Fields), combineOptions(Options), ResCodes, ResFields, ResDates, errcode)
End Function

Public Function vba_bbq(WindCodes As Variant, Fields As Variant, Optional Options As Variant, _
                    Optional ResCodes As Variant, Optional ResFields As Variant, Optional ResDates As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_bbq = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    vba_bbq = Windcom.bbq_syn(combineWindcodes(WindCodes), combineStrings(Fields), combineOptions(Options), ResCodes, ResFields, ResDates, errcode)
End Function

Public Function vba_wset(Tablename As Variant, Optional Options As Variant, _
                    Optional ResCodes As Variant, Optional ResFields As Variant, Optional ResDates As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_wset = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    vba_wset = Windcom.wset_syn(Tablename, combineOptions(Options), ResCodes, ResFields, ResDates, errcode)
End Function

Public Function vba_wgel(Funcname As Variant, Windid As Variant, Optional Options As Variant, _
                    Optional ResCodes As Variant, Optional ResFields As Variant, Optional ResDates As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_wgel = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    vba_wgel = Windcom.wgel_syn(Funcname, Windid, combineOptions(Options), ResCodes, ResFields, ResDates, errcode)
End Function

Public Function vba_wnd(windCode As Variant, startTime As Variant, endTime As Variant, Optional Options As Variant, _
                    Optional ResCodes As Variant, Optional ResFields As Variant, Optional ResDates As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_wnd = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    vba_wnd = Windcom.wnd_syn(windCode, startTime, endTime, combineOptions(Options), ResCodes, ResFields, ResDates, errcode)
End Function

Public Function vba_wnq(WindCodes As Variant, Optional Options As Variant, _
                    Optional ResCodes As Variant, Optional ResFields As Variant, Optional ResDates As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_wnq = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    vba_wnq = Windcom.wnq_syn(WindCodes, combineOptions(Options), ResCodes, ResFields, ResDates, errcode)
End Function

Public Function vba_wnqSubscribe(WindCodes As Variant, Optional Options As Variant, _
                    Optional ResCodes As Variant, Optional ResFields As Variant, Optional ResDates As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_wnqSubscribe = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    vba_wnqSubscribe = Windcom.wnq_syn(WindCodes, combineOptions(Options), ResCodes, ResFields, ResDates, errcode)
End Function

Public Function vba_wnc(windCode As Variant, Optional Options As Variant, _
                    Optional ResCodes As Variant, Optional ResFields As Variant, Optional ResDates As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_wnc = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    vba_wnc = Windcom.wnc_syn(windCode, combineOptions(Options), ResCodes, ResFields, ResDates, errcode)
End Function
    
Public Function vba_weqs(Planname As Variant, Optional Options As Variant, _
                    Optional ResCodes As Variant, Optional ResFields As Variant, Optional ResDates As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_weqs = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    vba_weqs = Windcom.weqs_syn(Planname, combineOptions(Options), ResCodes, ResFields, ResDates, errcode)
End Function

Public Function vba_tdays(startTime As Variant, endTime As Variant, Optional Options As Variant, _
                    Optional ResCodes As Variant, Optional ResFields As Variant, Optional ResDates As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_tdays = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    vba_tdays = Windcom.tdays_syn(startTime, endTime, combineOptions(Options), ResCodes, ResFields, ResDates, errcode)
End Function

Public Function vba_tdayscount(startTime As Variant, endTime As Variant, Optional Options As Variant, _
                    Optional ResCodes As Variant, Optional ResFields As Variant, Optional ResDates As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_tdayscount = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    vba_tdayscount = Windcom.tdayscount_syn(startTime, endTime, combineOptions(Options), ResCodes, ResFields, ResDates, errcode)
End Function

Public Function vba_tdaysoffset(startTime As Variant, Offset As Long, Optional Options As Variant, _
                    Optional ResCodes As Variant, Optional ResFields As Variant, Optional ResDates As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_tdaysoffset = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    vba_tdaysoffset = Windcom.tdaysoffset_syn(startTime, Offset, combineOptions(Options), ResCodes, ResFields, ResDates, errcode)
End Function

Public Function vba_wpf(Productname As Variant, PortfolioName As Variant, Optional Options As Variant, _
                    Optional ResCodes As Variant, Optional ResFields As Variant, Optional ResDates As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_wpf = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    vba_wpf = Windcom.wpf_syn(Productname, PortfolioName, combineOptions(Options), ResCodes, ResFields, ResDates, errcode)
End Function

Public Function vba_wupf(PortfolioName As Variant, TradeDate As Variant, WindCodes As Variant, Quantity As Variant, CostPrice As Variant, Optional Options As Variant, _
                    Optional ResCodes As Variant, Optional ResFields As Variant, Optional ResDates As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_wupf = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    
    vba_wupf = Windcom.wupf_syn(PortfolioName, combineStrings(TradeDate), combineWindcodes(WindCodes), combineStrings(Quantity), combineStrings(CostPrice), combineMultiOptions(Options, ","), ResCodes, ResFields, ResDates, errcode)
End Function

Public Function vba_wpd(PortfolioName As Variant, Fields As Variant, StartDate As Variant, EndDate As Variant, Optional Options As Variant, _
                    Optional ResCodes As Variant, Optional ResFields As Variant, Optional ResDates As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_wpd = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    vba_wpd = Windcom.wpd_syn(PortfolioName, combineStrings(Fields), StartDate, EndDate, combineOptions(Options), ResCodes, ResFields, ResDates, errcode)
End Function

Public Function vba_wps(PortfolioName As Variant, Fields As Variant, Optional Options As Variant, _
                    Optional ResCodes As Variant, Optional ResFields As Variant, Optional ResDates As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_wps = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    
    vba_wps = Windcom.wps_syn(PortfolioName, combineStrings(Fields), combineOptions(Options), ResCodes, ResFields, ResDates, errcode)
End Function

Public Function vba_htocode(codes As Variant, sec_type As Variant, Optional Options As Variant, _
                    Optional ResCodes As Variant, Optional ResFields As Variant, Optional ResDates As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_htocode = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    vba_htocode = Windcom.htocode(codes, sec_type, combineOptions(Options), ResCodes, ResFields, ResDates, errcode)
End Function

' Data Functions
Public Function vba_edb(WindCodes As Variant, StartDate As Variant, EndDate As Variant, Optional Options As Variant, _
                    Optional ResCodes As Variant, Optional ResFields As Variant, Optional ResDates As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_edb = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    vba_edb = Windcom.edb_syn(combineWindcodes(WindCodes), StartDate, EndDate, combineOptions(Options), ResCodes, ResFields, ResDates, errcode)
End Function

Public Function vba_bktstart(StrategyName As Variant, StartDate As Variant, EndDate As Variant, Optional Options As Variant, _
                    Optional ResFields As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_bktstart = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    
    vba_bktstart = Windcom.bktstart(StrategyName, StartDate, EndDate, combineOptions(Options), ResFields, errcode)
End Function

Public Function vba_bktquery(qrycode As Variant, qrytime As Variant, Optional Options As Variant, _
                    Optional ResFields As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_bktquery = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    
    vba_bktquery = Windcom.bktquery(qrycode, qrytime, combineOptions(Options), ResFields, errcode)
End Function

Public Function vba_bktorder(TradeTime As Variant, SecurityCode As Variant, TradeSide As Variant, TradeVol As Variant, Optional Options As Variant, _
                    Optional ResFields As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_bktorder = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    
    vba_bktorder = Windcom.bktorder(TradeTime, combineWindcodes(SecurityCode), combineStrings(TradeSide), combineStrings(TradeVol), combineMultiOptions(Options, ","), ResFields, errcode)
End Function

Public Function vba_bktstatus(Optional Options As Variant, _
                    Optional ResFields As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_bktstatus = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    
    vba_bktstatus = Windcom.bktstatus(combineOptions(Options), ResFields, errcode)
End Function

Public Function vba_bktend(Optional Options As Variant, _
                    Optional ResFields As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_bktend = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    
    vba_bktend = Windcom.bktend(combineOptions(Options), ResFields, errcode)
End Function

Public Function vba_bktsummary(BktID As Variant, View As Variant, Optional Options As Variant, _
                    Optional ResFields As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_bktsummary = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    
    vba_bktsummary = Windcom.bktsummary(BktID, View, combineOptions(Options), ResFields, errcode)
End Function

Public Function vba_bktdelete(BktID As Variant, Optional Options As Variant, _
                    Optional ResFields As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_bktdelete = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    
    vba_bktdelete = Windcom.bktdelete(BktID, combineOptions(Options), ResFields, errcode)
End Function

Public Function vba_bktstrategy(Optional Options As Variant, _
                    Optional ResFields As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_bktstrategy = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    
    vba_bktstrategy = Windcom.bktstrategy(combineOptions(Options), ResFields, errcode)
End Function

Public Function vba_bktfocus(StrategyID As Variant, Optional Options As Variant, _
                    Optional ResFields As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_bktfocus = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    
    vba_bktfocus = Windcom.bktfocus(StrategyID, combineOptions(Options), ResFields, errcode)
End Function

Public Function vba_bktshare(StrategyID As Variant, Optional Options As Variant, _
                    Optional ResFields As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_bktshare = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    
    vba_bktshare = Windcom.bktshare(StrategyID, combineOptions(Options), ResFields, errcode)
End Function

' Trade Functions
#If Win64 Then
Public Function vba_tLogon(BrokerID As Variant, DepartmentID As Variant, AccountID As Variant, Password As Variant, AccountType As Variant, Optional Options As Variant, _
                    Optional ResFields As Variant, Optional errcode As Long, Optional Callback As LongLong = 0) As Variant
#Else
Public Function vba_tLogon(BrokerID As Variant, DepartmentID As Variant, AccountID As Variant, Password As Variant, AccountType As Variant, Optional Options As Variant, _
                    Optional ResFields As Variant, Optional errcode As Long, Optional Callback As Long = 0) As Variant
#End If
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_tLogon = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    vba_tLogon = Windcom.tLogon_vba(combineStrings(BrokerID, "$$"), combineStrings(DepartmentID, "$$"), combineStrings(AccountID, "$$"), combineStrings(Password, "$$"), combineStrings(AccountType, "$$"), combineMultiOptions(Options), ResFields, errcode, Callback)
End Function

Public Function vba_tLogout(Optional LogonID As Long = 0, Optional Options As Variant = "", _
                    Optional ResFields As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_tLogout = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    If LogonID = 0 Then
        vba_tLogout = Windcom.tLogout(Options, ResFields, errcode)
    Else
        Dim st As String
        st = "LogonID=" & LogonID
        If Len(Options) <> 0 Then st = st & ";" & combineMultiOptions(Options)
        vba_tLogout = Windcom.tLogout(st, ResFields, errcode)
    End If
End Function

Public Function vba_tSendOrder(windCode As Variant, TradeSide As Variant, OrderPrice As Variant, OrderVolume As Variant, Optional Options As Variant, _
                    Optional ResFields As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_tSendOrder = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    vba_tSendOrder = Windcom.tSendOrder(combineWindcodes(windCode, "$$"), combineStrings(TradeSide, "$$"), combineStrings(OrderPrice, "$$"), combineStrings(OrderVolume, "$$"), combineMultiOptions(Options), ResFields, errcode)
End Function

Public Function vba_tSendOperate(windCode As Variant, OperateType As Variant, OrderVolume As Variant, Optional Options As Variant, _
                    Optional ResFields As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_tSendOperate = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    vba_tSendOperate = Windcom.tSendOperate(combineWindcodes(windCode, "$$"), combineStrings(OperateType, "$$"), combineStrings(OrderVolume, "$$"), combineMultiOptions(Options), ResFields, errcode)
End Function

Public Function vba_tCancelOrder(OrderNumber As Variant, Optional Options As Variant, _
                    Optional ResFields As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_tCancelOrder = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    vba_tCancelOrder = Windcom.tCancelOrder(combineStrings(OrderNumber, "$$"), combineMultiOptions(Options), ResFields, errcode)
End Function

Public Function vba_tQuery(QueryCode As Variant, Optional Options As Variant, _
                    Optional ResFields As Variant, Optional errcode As Long) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_tQuery = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    vba_tQuery = Windcom.tQuery(QueryCode, combineMultiOptions(Options), ResFields, errcode)
End Function

' Assistant Functions
Public Function vba_IsConnected() As Boolean
Dim state, err As Long
    If Not bIsCreated Then
        vba_IsConnected = False
    Else
        state = -1
        On Error Resume Next
        state = Windcom.getConnectionState(err)
        If state = 2 Then
            vba_IsConnected = True
        Else
            vba_IsConnected = False
        End If
    End If
    
End Function

' WSQ subscribe
#If Win64 Then
Public Function vba_wsqSubscribe(WindCodes As Variant, Fields As Variant, Callback As LongLong, Optional errcode As Long) As Long
#Else
Public Function vba_wsqSubscribe(WindCodes As Variant, Fields As Variant, Callback As Long, Optional errcode As Long) As Long
#End If
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_wsqSubscribe = -40520004
        Exit Function
    End If
    vba_wsqSubscribe = Windcom.wsq_vba(combineWindcodes(WindCodes), combineStrings(Fields), "REALTIME=Y", Callback, errcode)
End Function

' TDQ subscribe
#If Win64 Then
Public Function vba_tdqSubscribe(WindCodes As Variant, Fields As Variant, Callback As LongLong, Optional errcode As Long) As Long
#Else
Public Function vba_tdqSubscribe(WindCodes As Variant, Fields As Variant, Callback As Long, Optional errcode As Long) As Long
#End If
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_tdqSubscribe = -40520004
        Exit Function
    End If
    vba_tdqSubscribe = Windcom.tdq_vba(combineWindcodes(WindCodes), combineStrings(Fields), "REALTIME=Y", Callback, errcode)
End Function

' BBQ subscribe
#If Win64 Then
Public Function vba_bbqSubscribe(WindCodes As Variant, Fields As Variant, Callback As LongLong, Optional errcode As Long) As Long
#Else
Public Function vba_bbqSubscribe(WindCodes As Variant, Fields As Variant, Callback As Long, Optional errcode As Long) As Long
#End If
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_bbqSubscribe = -40520004
        Exit Function
    End If
    vba_bbqSubscribe = Windcom.bbq_vba(combineWindcodes(WindCodes), combineStrings(Fields), "REALTIME=Y", Callback, errcode)
End Function

Public Sub vba_cancelSubscribe(subID As Long)
    If vba_IsConnected() Then
        Windcom.cancelrequest (subID)
    End If
End Sub

'app通信所用
' app认证
Public Function vba_wappAuth(appKey As Variant, appSecret As Variant, Optional Options As Variant) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_wappAuth = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    
    vba_wappAuth = Windcom.wappAuth_syn(appKey, appSecret, combineOptions(Options), ResFields, errcode)
    
End Function
' app与大奖章网站通信
' type_id :   message_put; message_get; app_version; app_fps; app_data_get; app_data_put
Public Function vba_wappMessage(type_id As Variant, message As Variant, Optional Options As Variant) As Variant
    If Not vba_IsConnected() Then
        errcode = -40520004
        vba_wappMessage = "You didn't connect to wind service, Please call vba_start firstly!"
        Exit Function
    End If
    
    vba_wappMessage = Windcom.wappMessage_syn(type_id, message, combineOptions(Options), ResFields, errcode)
    
End Function

' Internal use
Private Sub WindDataHandler(ByVal state As Long, ByVal requestid As Long, ByVal errorCode As Long)

End Sub

' Internal use
Private Function combineWindcodes(Arr, Optional delim As String = ",", Optional errcode As Long) As Variant
Dim low As Long
Dim low1 As Long
Dim high As Long
Dim high1 As Long
Dim str As String
Dim i As Integer
Dim j As Integer

    If IsArray(Arr) Then
        On Error GoTo TwoDimE
        high = UBound(Arr, 3)
        On Error GoTo 0
        
        low1 = LBound(Arr, 1)
        high1 = UBound(Arr, 1)
        low = LBound(Arr, 2)
        high = UBound(Arr, 2)
        If high1 - low1 > 0 Then    ' full wset data
            str = Arr(low1 + 1, low, low)
            For i = low + 1 To high
                str = str & delim & Arr(low1 + 1, i, low)
            Next i
        Else                        ' only_windcode wset data
            str = Arr(low1, low, low)
            For i = low + 1 To high
                str = str & delim & Arr(low1, i, low)
            Next i
        End If
        combineWindcodes = str
        Exit Function
TwoDimE:
        Resume TwoDim
TwoDim:
        On Error GoTo OneDimE
        low = LBound(Arr, 2)
        high = UBound(Arr, 2)
        On Error GoTo 0
        low1 = LBound(Arr, 1)
        high1 = UBound(Arr, 1)
        
        str = Arr(low1, low)
        For i = low + 1 To high
            str = str & delim & Arr(low1, i)
        Next i
        For i = low1 + 1 To high1
            For j = low To high
                str = str & delim & Arr(i, j)
            Next j
        Next i
        combineWindcodes = str
        Exit Function
        
OneDimE: ' one dimension
        Resume OneDim
OneDim:
        On Error GoTo 0
        low = LBound(Arr)
        high = UBound(Arr)
        
        str = Arr(low)
        For i = low + 1 To high
            str = str & delim & Arr(i)
        Next i
        
        combineWindcodes = str
    Else
        combineWindcodes = Arr
    End If
    
End Function

' Internal use
Private Function combineStrings(Arr, Optional delim As String = ",", Optional errcode As Long) As Variant
Dim low As Long
Dim low1 As Long
Dim high As Long
Dim high1 As Long
Dim str As String
Dim i As Integer
Dim j As Integer

    If IsArray(Arr) Then
    
        On Error GoTo OneDim
        low = LBound(Arr, 2)
        high = UBound(Arr, 2)
        On Error GoTo 0
        low1 = LBound(Arr, 1)
        high1 = UBound(Arr, 1)
        
        str = CStr(Arr(low1, low))
        For i = low + 1 To high
            str = str & delim & CStr(Arr(low1, i))
        Next i
        For i = low1 + 1 To high1
            For j = low To high
                str = str & delim & CStr(Arr(i, j))
            Next j
        Next i
        combineStrings = str
        Exit Function
OneDim:
        low = LBound(Arr)       'one dimension array
        high = UBound(Arr)
        str = CStr(Arr(low))
        For i = low + 1 To high
            str = str & delim & CStr(Arr(i))
        Next i
        combineStrings = str
    Else
        combineStrings = Arr
    End If
End Function

' Internal use
Private Function combineOptions(Arr, Optional errcode As Long) As Variant
Dim low As Long
Dim low1 As Long
Dim high As Long
Dim high1 As Long
Dim str As String
Dim i As Integer
Dim j As Integer

    combineOptions = ""
    If IsMissing(Arr) Then Exit Function
        
    If IsArray(Arr) Then
    
        On Error GoTo OneDim
        low = LBound(Arr, 2)
        high = UBound(Arr, 2)
        On Error GoTo 0
        low1 = LBound(Arr, 1)
        high1 = UBound(Arr, 1)
        
        If high1 - low1 = 1 Then
            str = Arr(low1, low) & "=" & Arr(high1, low)
            For i = low + 1 To high
                str = str & ";" & Arr(low1, i) & "=" & Arr(high1, i)
            Next i
        ElseIf high - low = 1 Then
            str = Arr(low1, low) & "=" & Arr(low1, high)
            For i = low1 + 1 To high1
                str = str & ";" & Arr(i, low) & "=" & Arr(i, high)
            Next i
        Else
            str = Arr(low1, low)
            For i = low + 1 To high
                str = str & ";" & Arr(low1, i)
            Next i
            For i = low1 + 1 To high1
                For j = low To high
                    str = str & ";" & Arr(i, j)
                Next j
            Next i
        End If
        
        combineOptions = str
        Exit Function
OneDim:
        low = LBound(Arr)       'one dimension array
        high = UBound(Arr)
        str = Arr(low)
        For i = low + 1 To high
            str = str & ";" & Arr(i)
        Next i
        combineOptions = str
    Else
        combineOptions = Arr
    End If
    
End Function

' Internal use
Private Function combineMultiOptions(Arr, Optional delim As String = "$$", Optional errcode As Long) As Variant
Dim low As Long
Dim low1 As Long
Dim high As Long
Dim high1 As Long
Dim str As String
Dim i As Integer
Dim j As Integer

    If IsArray(Arr) Then
    
        On Error GoTo OneDim
        low = LBound(Arr, 2)
        high = UBound(Arr, 2)
        On Error GoTo 0
        low1 = LBound(Arr, 1)
        high1 = UBound(Arr, 1)
        

        str = Arr(low1, low) & "=" & Arr(low1 + 1, low)
        For j = low1 + 2 To high1
            str = str & delim & Arr(j, low)
        Next j
        
        For i = low + 1 To high
            str = str & ";" & Arr(low1, i) & "=" & Arr(low1 + 1, i)
            For j = low1 + 2 To high1
                str = str & delim & Arr(j, i)
            Next j
        Next i
        
        combineMultiOptions = str
        Exit Function
OneDim:
        low = LBound(Arr)       'one dimension array
        high = UBound(Arr)
        str = Arr(low)
        For i = low + 1 To high
            str = str & ";" & Arr(i)
        Next i
        combineMultiOptions = str
    Else
        combineMultiOptions = Arr
    End If
    
End Function

