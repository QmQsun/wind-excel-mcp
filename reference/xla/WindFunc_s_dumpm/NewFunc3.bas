Attribute VB_Name = "NewFunc3"

'预测每股收益(明细值),S_Est_EPS_Inst
Function s_est_eps_inst(WINDCODE_ As Variant, RPTYEAR_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_est_eps_inst = WindFunc2("s_est_eps_inst", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), RPTYEAR_, optionalParams, Null, Null)
End Function

'预测主营业务收入(明细值),S_Est_Sales_Inst
Function S_Est_Sales_Inst(WINDCODE_ As Variant, RPTYEAR_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    S_Est_Sales_Inst = WindFunc2("s_est_sales_inst", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), RPTYEAR_, optionalParams, Null, Null)
End Function

'预测净利润(明细值),S_Est_NetProfit_Inst
Function S_Est_NetProfit_Inst(WINDCODE_ As Variant, RPTYEAR_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    S_Est_NetProfit_Inst = WindFunc2("s_est_netprofit_inst", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), RPTYEAR_, optionalParams, Null, Null)
End Function

'机构最近预测时间(新增),s_est_estnewtime_inst
Function s_est_estnewtime_inst(WINDCODE_ As Variant, RPTYEAR_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_est_estnewtime_inst = WindFunc2("s_est_estnewtime_inst", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), RPTYEAR_, optionalParams, Null, Null)
End Function

'预测研究员(新增),s_est_estanalyst
Function s_est_estanalyst(WINDCODE_ As Variant, RPTYEAR_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_est_estanalyst = WindFunc2("s_est_estanalyst", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), RPTYEAR_, optionalParams, Null, Null)
End Function

'内容,s_est_rptabstract_inst
Function s_est_rptabstract_inst(WINDCODE_ As Variant, EndDate_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_est_rptabstract_inst = WindFunc2("s_est_rptabstract_inst", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(EndDate_), optionalParams)
End Function

'本次最低目标价,s_est_highprice_inst
Function s_est_highprice_inst(WINDCODE_ As Variant, EndDate_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_est_highprice_inst = WindFunc2("s_est_highprice_inst", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(EndDate_), optionalParams)
End Function

'本次最高目标价,s_est_lowprice_inst
Function s_est_lowprice_inst(WINDCODE_ As Variant, EndDate_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_est_lowprice_inst = WindFunc2("s_est_lowprice_inst", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(EndDate_), optionalParams)
End Function

'前次最低目标价,s_est_prehighprice_inst
Function s_est_prehighprice_inst(WINDCODE_ As Variant, EndDate_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_est_prehighprice_inst = WindFunc2("s_est_prehighprice_inst", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(EndDate_), optionalParams)
End Function

'前次最高目标价,s_est_prelowprice_inst
Function s_est_prelowprice_inst(WINDCODE_ As Variant, EndDate_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_est_prelowprice_inst = WindFunc2("s_est_prelowprice_inst", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(EndDate_), optionalParams)
End Function

'报告标题,s_est_rpttitle_inst
Function s_est_rpttitle_inst(WINDCODE_ As Variant, EndDate_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_est_rpttitle_inst = WindFunc2("s_est_rpttitle_inst", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(EndDate_), optionalParams)
End Function

'机构投资评级(原始)(新增),s_est_orgrating_inst
Function s_est_orgrating_inst(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_est_orgrating_inst = WindFunc2("s_est_orgrating_inst", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), optionalParams, Null, Null, Null)
End Function

'机构投资评级(标准化得分)(新增),s_est_scorerating_inst
Function s_est_scorerating_inst(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_est_scorerating_inst = WindFunc2("s_est_scorerating_inst", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), optionalParams, Null, Null, Null)
End Function

'机构投资评级(标准化评级)(新增),s_est_stdrating_inst
Function s_est_stdrating_inst(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_est_stdrating_inst = WindFunc2("s_est_stdrating_inst", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), optionalParams, Null, Null, Null)
End Function

'机构最近评级时间(新增),s_est_newratingtime_inst
Function s_est_newratingtime_inst(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_est_newratingtime_inst = WindFunc2("s_est_newratingtime_inst", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), optionalParams, Null, Null, Null)
End Function

'机构首次评级时间(新增),s_est_frstratingtime_inst
Function s_est_frstratingtime_inst(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_est_frstratingtime_inst = WindFunc2("s_est_frstratingtime_inst", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), optionalParams, Null, Null, Null, Null)
End Function

'评级研究员(新增),s_est_ratinganalyst
Function s_est_ratinganalyst(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_est_ratinganalyst = WindFunc2("s_est_ratinganalyst", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), optionalParams, Null, Null, Null)
End Function

'交易佣金(明细值),F_commission_Detailed
Function F_commission_Detailed(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    F_commission_Detailed = WindFunc2("f_commission_detailed", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams, Null, Null, Null)
End Function

'分行业市值占股票投资市值比,F_PRT_StockValue_IndustryToStock
Function F_PRT_StockValue_IndustryToStock(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    F_PRT_StockValue_IndustryToStock = WindFunc2("f_prt_stockvalue_industrytostock", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams, Null, Null, Null)
End Function

'分行业市值占基金资产净值比,F_PRT_StockValue_IndustryToNAV
Function F_PRT_StockValue_IndustryToNAV(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    F_PRT_StockValue_IndustryToNAV = WindFunc2("f_prt_stockvalue_industrytonav", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams, Null, Null, Null)
End Function

'分行业市值占基金资产总值比,F_PRT_StockValue_IndustryToAsset
Function F_PRT_StockValue_IndustryToAsset(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    F_PRT_StockValue_IndustryToAsset = WindFunc2("f_prt_stockvalue_industrytoasset", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams, Null, Null, Null)
End Function

'连续平值期权代码 ,w_cont_atm_code
Function w_cont_atm_code(WINDCODE_ As Variant, TRADEDATE_ As Variant, Month_ As Integer, OptionType_ As String, UnderType_ As String, Strike_ As Integer, AdjustmentState_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_cont_atm_code = WindFunc2("w_cont_atm_code", 7, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), Month_, OptionType_, UnderType_, Strike_, AdjustmentState_, optionalParams)
End Function


'2025/01/21
'所属恒生行业代码 ,hks_info_industry_hscode
Function hks_info_industry_hscode(WINDCODE_ As Variant, TYPE_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_info_industry_hscode = WindFunc2("hks_info_industry_hscode", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), TYPE_, optionalParams)
End Function

'所属挂牌标准(支持历史) ,s_neeq_standard2
Function s_neeq_standard2(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_neeq_standard2 = WindFunc2("s_neeq_standard2", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'交易所最新确认文件文号 ,b_elcd_number
Function b_elcd_number(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_elcd_number = WindFunc2("b_elcd_number", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'境内代理人 ,f_info_recognitionrep
Function f_info_recognitionrep(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_recognitionrep = WindFunc2("f_info_recognitionrep", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'ESG独立报告发布日期 ,s_esg_reptdate_wind
Function s_esg_reptdate_wind(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_esg_reptdate_wind = WindFunc2("s_esg_reptdate_wind", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'交易性金融资产(合计) ,s_stmnote_tfatotal
Function s_stmnote_tfatotal(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_tfatotal = WindFunc2("s_stmnote_tfatotal", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'交易性金融资产-股票/股权 ,s_stmnote_tfa_1
Function s_stmnote_tfa_1(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_tfa_1 = WindFunc2("s_stmnote_tfa_1", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'交易性金融资产-贵金属 ,s_stmnote_tfa_2
Function s_stmnote_tfa_2(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_tfa_2 = WindFunc2("s_stmnote_tfa_2", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'交易性金融资产-基金(合计) ,s_stmnote_tfa_3
Function s_stmnote_tfa_3(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_tfa_3 = WindFunc2("s_stmnote_tfa_3", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'交易性金融资产-基金(其他) ,s_stmnote_tfa_4
Function s_stmnote_tfa_4(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_tfa_4 = WindFunc2("s_stmnote_tfa_4", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'交易性金融资产-私募基金 ,s_stmnote_tfa_5
Function s_stmnote_tfa_5(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_tfa_5 = WindFunc2("s_stmnote_tfa_5", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'交易性金融资产-公募基金 ,s_stmnote_tfa_6
Function s_stmnote_tfa_6(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_tfa_6 = WindFunc2("s_stmnote_tfa_6", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'交易性金融资产-票据 ,s_stmnote_tfa_7
Function s_stmnote_tfa_7(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_tfa_7 = WindFunc2("s_stmnote_tfa_7", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'交易性金融资产-其他 ,s_stmnote_tfa_8
Function s_stmnote_tfa_8(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_tfa_8 = WindFunc2("s_stmnote_tfa_8", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'交易性金融资产-权益工具 ,s_stmnote_tfa_9
Function s_stmnote_tfa_9(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_tfa_9 = WindFunc2("s_stmnote_tfa_9", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'交易性金融资产-债券/债务 ,s_stmnote_tfa_10
Function s_stmnote_tfa_10(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_tfa_10 = WindFunc2("s_stmnote_tfa_10", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'交易性金融资产-信托 ,s_stmnote_tfa_11
Function s_stmnote_tfa_11(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_tfa_11 = WindFunc2("s_stmnote_tfa_11", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'交易性金融资产-理财产品 ,s_stmnote_tfa_12
Function s_stmnote_tfa_12(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_tfa_12 = WindFunc2("s_stmnote_tfa_12", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'交易性金融资产-永续债/优先股 ,s_stmnote_tfa_13
Function s_stmnote_tfa_13(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_tfa_13 = WindFunc2("s_stmnote_tfa_13", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'交易性金融资产-资管产品 ,s_stmnote_tfa_14
Function s_stmnote_tfa_14(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_tfa_14 = WindFunc2("s_stmnote_tfa_14", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'交易性金融资产-非上市股权 ,s_stmnote_tfa_15
Function s_stmnote_tfa_15(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_tfa_15 = WindFunc2("s_stmnote_tfa_15", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function
'2025/02/06
'指定日期担保余额 ,b_info_spedatguabal
Function b_info_spedatguabal(WINDCODE_ As Variant, Year_ As Integer, P1_ As Integer, Grarantee_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_spedatguabal = WindFunc2("b_info_spedatguabal", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Year_, P1_, Grarantee_, optionalParams)
End Function

'2025/2/20
'有效专利总数 ,hks_esg_invention
Function hks_esg_invention(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_esg_invention = WindFunc2("hks_esg_invention", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'新业务价值率(寿险) ,s_stmnote_insur_21
Function s_stmnote_insur_21(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_insur_21 = WindFunc2("s_stmnote_insur_21", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'费用化研发支出 ,s_stmnote_rdeco
Function s_stmnote_rdeco(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_rdeco = WindFunc2("s_stmnote_rdeco", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'资本化研发支出 ,s_stmnote_rdeca
Function s_stmnote_rdeca(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_rdeca = WindFunc2("s_stmnote_rdeca", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'研发支出-工资薪酬 ,s_stmnote_rdes
Function s_stmnote_rdes(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_rdes = WindFunc2("s_stmnote_rdes", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'研发支出-折旧摊销 ,s_stmnote_rded
Function s_stmnote_rded(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_rded = WindFunc2("s_stmnote_rded", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'研发支出-材料、燃料和动力费 ,s_stmnote_rdemfp
Function s_stmnote_rdemfp(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_rdemfp = WindFunc2("s_stmnote_rdemfp", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'研发支出-直接投入 ,s_stmnote_rdedi
Function s_stmnote_rdedi(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_rdedi = WindFunc2("s_stmnote_rdedi", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'研发支出-其他 ,s_stmnote_rdeo
Function s_stmnote_rdeo(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_rdeo = WindFunc2("s_stmnote_rdeo", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'N挡平值期权代码 ,w_info_nth_atmcode
Function w_info_nth_atmcode(WINDCODE_ As Variant, TRADEDATE_ As Variant, OptionExpir_ As Variant, OptionType_ As String, StrikeRank_ As Integer, AdjustmentState_ As String, Exercisetype_ As String, TermType_ As String, Multipliertype As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_info_nth_atmcode = WindFunc2("w_info_nth_atmcode", 9, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), GetValidDate(OptionExpir_), OptionType_, StrikeRank_, AdjustmentState_, Exercisetype_, TermType_, Multipliertype, optionalParams)
End Function

'市净率PB(LF,中位数) ,i_val_pb_median
Function i_val_pb_median(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    i_val_pb_median = WindFunc2("i_val_pb_median", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "I"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'联席全球协调人(海外) ,b_agency_coordinator
Function b_agency_coordinator(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_agency_coordinator = WindFunc2("b_agency_coordinator", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'终止上市原因 ,s_info_delistreason
Function s_info_delistreason(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_info_delistreason = WindFunc2("s_info_delistreason", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), optionalParams)
End Function

'备用信用证提供方 ,b_agency_sblc
Function b_agency_sblc(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_agency_sblc = WindFunc2("b_agency_sblc", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'净资产负债率 ,s_stmnote_sec_9
Function s_stmnote_sec_9(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_sec_9 = WindFunc2("s_stmnote_sec_9", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'要约起始日期 ,b_info_startdateoffer
Function b_info_startdateoffer(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_startdateoffer = WindFunc2("b_info_startdateoffer", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_), optionalParams)
End Function

'要约截止日期 ,b_info_offerddl
Function b_info_offerddl(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_offerddl = WindFunc2("b_info_offerddl", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_), optionalParams)
End Function

'要约注销日 ,b_info_offercncltndate
Function b_info_offercncltndate(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_offercncltndate = WindFunc2("b_info_offercncltndate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_), optionalParams)
End Function

'要约金额 ,b_info_offeramt
Function b_info_offeramt(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_offeramt = WindFunc2("b_info_offeramt", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_), optionalParams)
End Function

'未要约金额 ,b_info_unofferamt
Function b_info_unofferamt(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_unofferamt = WindFunc2("b_info_unofferamt", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_), optionalParams)
End Function

'要约收购价格全价 ,b_info_fullofferacqpx
Function b_info_fullofferacqpx(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_fullofferacqpx = WindFunc2("b_info_fullofferacqpx", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_), optionalParams)
End Function

'要约收购价格净价 ,b_info_netofferacqpx
Function b_info_netofferacqpx(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_netofferacqpx = WindFunc2("b_info_netofferacqpx", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_), optionalParams)
End Function

'要约时间 ,b_info_offertime
Function b_info_offertime(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_offertime = WindFunc2("b_info_offertime", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_), optionalParams)
End Function

'年度现金分红次数(已宣告) ,hks_div_freqard
Function hks_div_freqard(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_div_freqard = WindFunc2("hks_div_freqard", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

' 2025/02/27
'债券期限(文字/加权) ,b_info_term3
Function b_info_term3(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_term3 = WindFunc2("b_info_term3", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'Delta平值期权代码 ,w_info_delta_atmcode
Function w_info_delta_atmcode(WINDCODE_ As Variant, TRADEDATE_ As Variant, OptionalExpir_ As Variant, OptionType_ As String, Delta_ As Double, AdjustmentState_ As String, Exercisetype_ As String, TermType_ As String, Multipliertype_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_info_delta_atmcode = WindFunc2("w_info_delta_atmcode", 9, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), GetValidDate(OptionalExpir_), OptionType_, Delta_, AdjustmentState_, Exercisetype_, TermType_, Multipliertype_, optionalParams)
End Function

'所属SIC行业名称(美股) ,hks_info_industry_sic
Function hks_info_industry_sic(WINDCODE_ As Variant, TRADEDATE_ As Variant, TYPE_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_info_industry_sic = WindFunc2("hks_info_industry_sic", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(TRADEDATE_), TYPE_, optionalParams)
End Function

'所属SIC行业代码(美股) ,hks_info_industry_siccode
Function hks_info_industry_siccode(WINDCODE_ As Variant, TRADEDATE_ As Variant, TYPE_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_info_industry_siccode = WindFunc2("hks_info_industry_siccode", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(TRADEDATE_), TYPE_, optionalParams)
End Function

'应收票据-商业承兑汇票 ,s_stmnote_nr_1
Function s_stmnote_nr_1(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_nr_1 = WindFunc2("s_stmnote_nr_1", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'应收票据-银行承兑汇票 ,s_stmnote_nr_2
Function s_stmnote_nr_2(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_nr_2 = WindFunc2("s_stmnote_nr_2", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'应收票据-其他 ,s_stmnote_nr_3
Function s_stmnote_nr_3(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_nr_3 = WindFunc2("s_stmnote_nr_3", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'应收票据-合计 ,s_stmnote_nr_total
Function s_stmnote_nr_total(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_nr_total = WindFunc2("s_stmnote_nr_total", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

' 2025/03/06
'活跃期权标的代码 ,w_active_op_undly
Function w_active_op_undly(WINDCODE_ As Variant, TRADEDATE_ As Variant, Exercisetype_ As String, TermType_ As String, Multipliertype As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_active_op_undly = WindFunc2("w_active_op_undly", 5, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), Exercisetype_, TermType_, Multipliertype, optionalParams)
End Function

'所属Wind行业名称(穿透信用主体)(2024) ,b_issuer_actual_windindustry2024
Function b_issuer_actual_windindustry2024(WINDCODE_ As Variant, TYPE_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_issuer_actual_windindustry2024 = WindFunc2("b_issuer_actual_windindustry2024", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), TYPE_, optionalParams)
End Function

' 2025/03/12
'是否所属债券概念板块 ,b_info_bondconsector
Function b_info_bondconsector(WINDCODE_ As Variant, SectorID_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_bondconsector = WindFunc2("b_info_bondconsector", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), SectorID_, optionalParams)
End Function

' 2025/03/25
'分出再保险合同资产 ,s_stm07_bs_crcassets
Function s_stm07_bs_crcassets(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stm07_bs_crcassets = WindFunc2("s_stm07_bs_crcassets", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'分出再保险合同负债 ,s_stm07_bs_crcliab
Function s_stm07_bs_crcliab(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stm07_bs_crcliab = WindFunc2("s_stm07_bs_crcliab", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'保险服务费用 ,s_stm07_is_inssvccosts
Function s_stm07_is_inssvccosts(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stm07_is_inssvccosts = WindFunc2("s_stm07_is_inssvccosts", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'分出保费的分摊 ,s_stm07_is_apportcedprem
Function s_stm07_is_apportcedprem(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stm07_is_apportcedprem = WindFunc2("s_stm07_is_apportcedprem", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'摊回保险服务费用 ,s_stm07_is_amortinssvcco
Function s_stm07_is_amortinssvcco(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stm07_is_amortinssvcco = WindFunc2("s_stm07_is_amortinssvcco", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'承保财务损失 ,s_stm07_is_uwfinloss
Function s_stm07_is_uwfinloss(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stm07_is_uwfinloss = WindFunc2("s_stm07_is_uwfinloss", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'分出再保险财务损益 ,s_stm07_is_cedreinsfingl
Function s_stm07_is_cedreinsfingl(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stm07_is_cedreinsfingl = WindFunc2("s_stm07_is_cedreinsfingl", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'收到签发保险合同保费取得的现金 ,s_stm07_cs_cashrecprem
Function s_stm07_cs_cashrecprem(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stm07_cs_cashrecprem = WindFunc2("s_stm07_cs_cashrecprem", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'收到分入再保险合同的现金净额 ,s_stm07_cs_ntcashrecced
Function s_stm07_cs_ntcashrecced(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stm07_cs_ntcashrecced = WindFunc2("s_stm07_cs_ntcashrecced", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'支付签发保险合同赔款的现金 ,s_stm07_cs_cashpaidclaim
Function s_stm07_cs_cashpaidclaim(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stm07_cs_cashpaidclaim = WindFunc2("s_stm07_cs_cashpaidclaim", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'支付分出再保险合同的现金净额 ,s_stm07_cs_ntcashpaidcrc
Function s_stm07_cs_ntcashpaidcrc(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stm07_cs_ntcashpaidcrc = WindFunc2("s_stm07_cs_ntcashpaidcrc", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'保单质押贷款净增加额 ,s_stm07_cs_ntincloanpled
Function s_stm07_cs_ntincloanpled(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stm07_cs_ntincloanpled = WindFunc2("s_stm07_cs_ntincloanpled", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'单季度.保险服务费用 ,s_qstm07_is_inssvccosts
Function s_qstm07_is_inssvccosts(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_qstm07_is_inssvccosts = WindFunc2("s_qstm07_is_inssvccosts", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'单季度.分出保费的分摊 ,s_qstm07_is_apportcedprem
Function s_qstm07_is_apportcedprem(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_qstm07_is_apportcedprem = WindFunc2("s_qstm07_is_apportcedprem", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'单季度.摊回保险服务费用 ,s_qstm07_is_amortinssvcco
Function s_qstm07_is_amortinssvcco(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_qstm07_is_amortinssvcco = WindFunc2("s_qstm07_is_amortinssvcco", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'单季度.承保财务损失 ,s_qstm07_is_uwfinloss
Function s_qstm07_is_uwfinloss(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_qstm07_is_uwfinloss = WindFunc2("s_qstm07_is_uwfinloss", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'单季度.分出再保险财务损益 ,s_qstm07_is_cedreinsfingl
Function s_qstm07_is_cedreinsfingl(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_qstm07_is_cedreinsfingl = WindFunc2("s_qstm07_is_cedreinsfingl", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'单季度.收到签发保险合同保费取得的现金 ,s_qstm07_cs_cashrecprem
Function s_qstm07_cs_cashrecprem(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_qstm07_cs_cashrecprem = WindFunc2("s_qstm07_cs_cashrecprem", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'单季度.收到分入再保险合同的现金净额 ,s_qstm07_cs_ntcashrecced
Function s_qstm07_cs_ntcashrecced(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_qstm07_cs_ntcashrecced = WindFunc2("s_qstm07_cs_ntcashrecced", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'单季度.支付签发保险合同赔款的现金 ,s_qstm07_cs_cashpaidclaim
Function s_qstm07_cs_cashpaidclaim(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_qstm07_cs_cashpaidclaim = WindFunc2("s_qstm07_cs_cashpaidclaim", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'单季度.支付分出再保险合同的现金净额 ,s_qstm07_cs_ntcashpaidcrc
Function s_qstm07_cs_ntcashpaidcrc(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_qstm07_cs_ntcashpaidcrc = WindFunc2("s_qstm07_cs_ntcashpaidcrc", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'单季度.保单质押贷款净增加额 ,s_qstm07_cs_ntincloanpled
Function s_qstm07_cs_ntincloanpled(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_qstm07_cs_ntincloanpled = WindFunc2("s_qstm07_cs_ntincloanpled", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'前十大流通股东持股数量环比 ,s_holder_top10q_qoq
Function s_holder_top10q_qoq(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_holder_top10q_qoq = WindFunc2("s_holder_top10q_qoq", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'重仓行业市值占股票投资市值比(申万2021) ,f_prt_topsectortostock_sw2021
Function f_prt_topsectortostock_sw2021(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_topsectortostock_sw2021 = WindFunc2("f_prt_topsectortostock_sw2021", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), TopN, optionalParams)
End Function

'历史VaR ,f_risk_hvar
Function f_risk_hvar(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_risk_hvar = WindFunc2("f_risk_hvar", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(StartDate_), GetValidDate(EndDate_), optionalParams)
End Function

'地方政府债市值 ,f_prt_localgov
Function f_prt_localgov(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_localgov = WindFunc2("f_prt_localgov", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'地方政府债市值占基金资产净值比 ,f_prt_localgovtonav
Function f_prt_localgovtonav(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_localgovtonav = WindFunc2("f_prt_localgovtonav", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'地方政府债市值占债券投资净值比 ,f_prt_localgovtobond
Function f_prt_localgovtobond(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_localgovtobond = WindFunc2("f_prt_localgovtobond", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'地方政府债市值占基金资产总值比 ,f_prt_localgovtoasset
Function f_prt_localgovtoasset(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_localgovtoasset = WindFunc2("f_prt_localgovtoasset", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'中期票据占基金资产总值比 ,f_prt_mtntoasset
Function f_prt_mtntoasset(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_mtntoasset = WindFunc2("f_prt_mtntoasset", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'最新行权公告日 ,cb_clause_exannoundate
Function cb_clause_exannoundate(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    cb_clause_exannoundate = WindFunc2("cb_clause_exannoundate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(DEALDATE_), optionalParams)
End Function

'贵金属现货特殊时点价 ,fut_dq_price_premetals
Function fut_dq_price_premetals(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_dq_price_premetals = WindFunc2("fut_dq_price_premetals", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'女性员工人数 ,s_employee_f
Function s_employee_f(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_employee_f = WindFunc2("s_employee_f", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'男性员工人数 ,s_employee_m
Function s_employee_m(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_employee_m = WindFunc2("s_employee_m", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'差旅费(销售费用) ,s_stmnote_others_7647
Function s_stmnote_others_7647(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_others_7647 = WindFunc2("s_stmnote_others_7647", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'业务招待费(销售费用) ,s_stmnote_others_7648
Function s_stmnote_others_7648(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_others_7648 = WindFunc2("s_stmnote_others_7648", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function
'2025/03/31
'初始发行费用 ,s_ipo_initialexpense
Function s_ipo_initialexpense(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_ipo_initialexpense = WindFunc2("s_ipo_initialexpense", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), optionalParams)
End Function

'发行市净率(超额配售前) ,s_ipo_pb_overallotbf
Function s_ipo_pb_overallotbf(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_ipo_pb_overallotbf = WindFunc2("s_ipo_pb_overallotbf", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), optionalParams)
End Function

'网上发行获配户数 ,s_ipo_nooa
Function s_ipo_nooa(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_ipo_nooa = WindFunc2("s_ipo_nooa", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), optionalParams)
End Function

'首发基石投资者持股数量合计 ,hks_ipo_tquacs
Function hks_ipo_tquacs(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_ipo_tquacs = WindFunc2("hks_ipo_tquacs", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), optionalParams)
End Function

'首发基石投资者持股比例合计 ,hks_ipo_tpctcs
Function hks_ipo_tpctcs(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_ipo_tpctcs = WindFunc2("hks_ipo_tpctcs", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), optionalParams)
End Function

'证券最终修正久期 ,b_abs_finaladjdur
Function b_abs_finaladjdur(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_abs_finaladjdur = WindFunc2("b_abs_finaladjdur", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'发行分层占比 ,b_abs_issueprop
Function b_abs_issueprop(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_abs_issueprop = WindFunc2("b_abs_issueprop", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_), optionalParams)
End Function

'所属行政区划(穿透信用主体) ,b_issuer_actual_admin
Function b_issuer_actual_admin(WINDCODE_ As Variant, DivisionType_ As Integer, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_issuer_actual_admin = WindFunc2("b_issuer_actual_admin", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), DivisionType_, GetValidDate(DEALDATE_), optionalParams)
End Function

'预告归属于母公司所有者权益上限 ,s_profitnotice_oemax
Function s_profitnotice_oemax(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_profitnotice_oemax = WindFunc2("s_profitnotice_oemax", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'预告归属于母公司所有者权益下限 ,s_profitnotice_oemin
Function s_profitnotice_oemin(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_profitnotice_oemin = WindFunc2("s_profitnotice_oemin", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'上年同期归属于母公司所有者权益 ,s_profitnotice_lastoe
Function s_profitnotice_lastoe(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_profitnotice_lastoe = WindFunc2("s_profitnotice_lastoe", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function
' 2025/04/01
'前收盘价(可复权) ,b_dq_adjpreclose
Function b_dq_adjpreclose(WINDCODE_ As Variant, TRADEDATE_ As Variant, PriceType_ As Byte, AdjustType_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_dq_adjpreclose = WindFunc2("b_dq_adjpreclose", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(TRADEDATE_), PriceType_, AdjustType_, optionalParams)
End Function

'开盘价(可复权) ,b_dq_adjopen
Function b_dq_adjopen(WINDCODE_ As Variant, TRADEDATE_ As Variant, PriceType_ As Byte, AdjustType_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_dq_adjopen = WindFunc2("b_dq_adjopen", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(TRADEDATE_), PriceType_, AdjustType_, optionalParams)
End Function

'最高价(可复权) ,b_dq_adjhigh
Function b_dq_adjhigh(WINDCODE_ As Variant, TRADEDATE_ As Variant, PriceType_ As Byte, AdjustType_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_dq_adjhigh = WindFunc2("b_dq_adjhigh", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(TRADEDATE_), PriceType_, AdjustType_, optionalParams)
End Function

'最低价(可复权) ,b_dq_adjlow
Function b_dq_adjlow(WINDCODE_ As Variant, TRADEDATE_ As Variant, PriceType_ As Byte, AdjustType_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_dq_adjlow = WindFunc2("b_dq_adjlow", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(TRADEDATE_), PriceType_, AdjustType_, optionalParams)
End Function

'收盘价(可复权) ,b_dq_adjclose
Function b_dq_adjclose(WINDCODE_ As Variant, TRADEDATE_ As Variant, PriceType_ As Byte, AdjustType_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_dq_adjclose = WindFunc2("b_dq_adjclose", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(TRADEDATE_), PriceType_, AdjustType_, optionalParams)
End Function

'复权因子 ,b_dq_adjfactor
Function b_dq_adjfactor(WINDCODE_ As Variant, TRADEDATE_ As Variant, PriceType_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_dq_adjfactor = WindFunc2("b_dq_adjfactor", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(TRADEDATE_), PriceType_, optionalParams)
End Function

'区间前收盘价(可复权) ,b_pq_adjpreclose
Function b_pq_adjpreclose(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, PriceType_ As Byte, AdjustType_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_pq_adjpreclose = WindFunc2("b_pq_adjpreclose", 5, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(StartDate_), GetValidDate(EndDate_), PriceType_, AdjustType_, optionalParams)
End Function

'区间开盘价(可复权) ,b_pq_adjopen
Function b_pq_adjopen(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, PriceType_ As Byte, AdjustType_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_pq_adjopen = WindFunc2("b_pq_adjopen", 5, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(StartDate_), GetValidDate(EndDate_), PriceType_, AdjustType_, optionalParams)
End Function

'区间最高价(可复权) ,b_pq_adjhigh
Function b_pq_adjhigh(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, PriceType_ As Byte, AdjustType_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_pq_adjhigh = WindFunc2("b_pq_adjhigh", 5, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(StartDate_), GetValidDate(EndDate_), PriceType_, AdjustType_, optionalParams)
End Function

'区间最低价(可复权) ,b_pq_adjlow
Function b_pq_adjlow(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, PriceType_ As Byte, AdjustType_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_pq_adjlow = WindFunc2("b_pq_adjlow", 5, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(StartDate_), GetValidDate(EndDate_), PriceType_, AdjustType_, optionalParams)
End Function

'区间收盘价(可复权) ,b_pq_adjclose
Function b_pq_adjclose(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, PriceType_ As Byte, AdjustType_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_pq_adjclose = WindFunc2("b_pq_adjclose", 5, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(StartDate_), GetValidDate(EndDate_), PriceType_, AdjustType_, optionalParams)
End Function

'区间最高收盘价(可复权) ,b_pq_adjhighclose
Function b_pq_adjhighclose(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, PriceType_ As Byte, AdjustType_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_pq_adjhighclose = WindFunc2("b_pq_adjhighclose", 5, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(StartDate_), GetValidDate(EndDate_), PriceType_, AdjustType_, optionalParams)
End Function

'区间最低收盘价(可复权) ,b_pq_adjlowclose
Function b_pq_adjlowclose(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, PriceType_ As Byte, AdjustType_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_pq_adjlowclose = WindFunc2("b_pq_adjlowclose", 5, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(StartDate_), GetValidDate(EndDate_), PriceType_, AdjustType_, optionalParams)
End Function

'回售触发进度 ,cb_anal_puttrigprog
Function cb_anal_puttrigprog(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    cb_anal_puttrigprog = WindFunc2("cb_anal_puttrigprog", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'单季度.除税后利润 ,hks_qstm_is_60
Function hks_qstm_is_60(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, CURTYPE_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_qstm_is_60 = WindFunc2("hks_qstm_is_60", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(REPORTDATE_), TYPE_, GetValidCurType(CURTYPE_), optionalParams)
End Function

'回售进度比例 ,cb_anal_puttrigratio
Function cb_anal_puttrigratio(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    cb_anal_puttrigratio = WindFunc2("cb_anal_puttrigratio", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'回售触发情况 ,cb_anal_puttrigsit
Function cb_anal_puttrigsit(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    cb_anal_puttrigsit = WindFunc2("cb_anal_puttrigsit", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'回售触发日期 ,cb_anal_puttrigdate
Function cb_anal_puttrigdate(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    cb_anal_puttrigdate = WindFunc2("cb_anal_puttrigdate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'回售申报期 ,cb_anal_putdecperiod
Function cb_anal_putdecperiod(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    cb_anal_putdecperiod = WindFunc2("cb_anal_putdecperiod", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'下一回售条件起始日 ,cb_anal_putnxtdate
Function cb_anal_putnxtdate(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    cb_anal_putnxtdate = WindFunc2("cb_anal_putnxtdate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'赎回触发进度 ,cb_anal_caclltrigprog
Function cb_anal_caclltrigprog(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    cb_anal_caclltrigprog = WindFunc2("cb_anal_caclltrigprog", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'赎回进度比例 ,cb_anal_caclltrigratio
Function cb_anal_caclltrigratio(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    cb_anal_caclltrigratio = WindFunc2("cb_anal_caclltrigratio", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'赎回触发情况 ,cb_anal_caclltrigsit
Function cb_anal_caclltrigsit(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    cb_anal_caclltrigsit = WindFunc2("cb_anal_caclltrigsit", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'预计赎回触发提示日 ,cb_anal_caclldatehint
Function cb_anal_caclldatehint(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    cb_anal_caclldatehint = WindFunc2("cb_anal_caclldatehint", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'赎回触发日期 ,cb_anal_caclltrigdate
Function cb_anal_caclltrigdate(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    cb_anal_caclltrigdate = WindFunc2("cb_anal_caclltrigdate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'下一赎回条件起始日 ,cb_anal_cacllnxtdate
Function cb_anal_cacllnxtdate(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    cb_anal_cacllnxtdate = WindFunc2("cb_anal_cacllnxtdate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'下修触发进度 ,cb_anal_resettrigprog
Function cb_anal_resettrigprog(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    cb_anal_resettrigprog = WindFunc2("cb_anal_resettrigprog", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'下修进度比例 ,cb_anal_resettrigratio
Function cb_anal_resettrigratio(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    cb_anal_resettrigratio = WindFunc2("cb_anal_resettrigratio", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'下修触发情况 ,cb_anal_resettrigsit
Function cb_anal_resettrigsit(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    cb_anal_resettrigsit = WindFunc2("cb_anal_resettrigsit", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'预计下修触发提示日 ,cb_anal_resetdatehint
Function cb_anal_resetdatehint(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    cb_anal_resetdatehint = WindFunc2("cb_anal_resetdatehint", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'下修触发日期 ,cb_anal_resettrigdate
Function cb_anal_resettrigdate(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    cb_anal_resettrigdate = WindFunc2("cb_anal_resettrigdate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'转股价修正公告日 ,cb_anal_resetpubdate
Function cb_anal_resetpubdate(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    cb_anal_resetpubdate = WindFunc2("cb_anal_resetpubdate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'转股价修正日 ,cb_anal_resetdate
Function cb_anal_resetdate(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    cb_anal_resetdate = WindFunc2("cb_anal_resetdate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'转股价不修正公告日 ,cb_anal_noresetpubdate
Function cb_anal_noresetpubdate(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    cb_anal_noresetpubdate = WindFunc2("cb_anal_noresetpubdate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'下一转股价修正起始日 ,cb_anal_resetnxtdate
Function cb_anal_resetnxtdate(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    cb_anal_resetnxtdate = WindFunc2("cb_anal_resetnxtdate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'2025/04/09
'循环期截止日 ,b_abs_reinvestenddate
Function b_abs_reinvestenddate(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_abs_reinvestenddate = WindFunc2("b_abs_reinvestenddate", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'市盈率PE(TTM,剔除负值)分位数 ,i_val_penonngtv_percentile
Function i_val_penonngtv_percentile(WINDCODE_ As Variant, TRADEDATE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    i_val_penonngtv_percentile = WindFunc2("i_val_penonngtv_percentile", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "I"), GetValidDate(TRADEDATE_), GetValidDate(StartDate_), GetValidDate(EndDate_), optionalParams)
End Function

'应收账款-金额(按性质) ,s_stmnote_aramount_cat
Function s_stmnote_aramount_cat(WINDCODE_ As Variant, REPORTDATE_ As Variant, Category_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_aramount_cat = WindFunc2("s_stmnote_aramount_cat", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), Category_, optionalParams)
End Function

'应收账款-比例(按性质) ,s_stmnote_arratio_cat
Function s_stmnote_arratio_cat(WINDCODE_ As Variant, REPORTDATE_ As Variant, Category_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_arratio_cat = WindFunc2("s_stmnote_arratio_cat", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), Category_, optionalParams)
End Function

'年初至今涨跌幅 ,s_ytd_pctchange
Function s_ytd_pctchange(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_ytd_pctchange = WindFunc2("s_ytd_pctchange", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'到期日期 ,b_info_maturitdate
Function b_info_maturitdate(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_maturitdate = WindFunc2("b_info_maturitdate", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

' 2025/04/14
'保险资管调研次数 ,s_ir_nosoinam
Function s_ir_nosoinam(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_ir_nosoinam = WindFunc2("s_ir_nosoinam", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(StartDate_), GetValidDate(EndDate_), optionalParams)
End Function

'保险资管调研家数 ,s_ir_noinami
Function s_ir_noinami(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_ir_noinami = WindFunc2("s_ir_noinami", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(StartDate_), GetValidDate(EndDate_), optionalParams)
End Function

'调研最多的保险资管 ,s_ir_tmrinam
Function s_ir_tmrinam(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_ir_tmrinam = WindFunc2("s_ir_tmrinam", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(StartDate_), GetValidDate(EndDate_), optionalParams)
End Function

' 2025/04/15
'公司名称提取Wind债券代码(首只债券) ,corporatename_windbondcode_1st
Function corporatename_windbondcode_1st(CompanyName_ As String, BondType_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    corporatename_windbondcode_1st = WindFunc2("corporatename_windbondcode_1st", 2, 1, CompanyName_, BondType_, optionalParams)
End Function

'沉淀资金 ,fut_info_sunkcapital
Function fut_info_sunkcapital(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_info_sunkcapital = WindFunc2("fut_info_sunkcapital", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'资金流向 ,fut_info_capitalflow
Function fut_info_capitalflow(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_info_capitalflow = WindFunc2("fut_info_capitalflow", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'持仓额变化 ,fut_dq_oiamount
Function fut_dq_oiamount(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_dq_oiamount = WindFunc2("fut_dq_oiamount", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'专项债用作项目资本金 ,b_info_useasprojcap
Function b_info_useasprojcap(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_useasprojcap = WindFunc2("b_info_useasprojcap", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'专项项目数量 ,b_info_numspcproj
Function b_info_numspcproj(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_numspcproj = WindFunc2("b_info_numspcproj", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'专项债投向领域一级分类 ,b_info_sppboacfprcf
Function b_info_sppboacfprcf(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_sppboacfprcf = WindFunc2("b_info_sppboacfprcf", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'专项债投向领域二级分类 ,b_info_sppboacfsccf
Function b_info_sppboacfsccf(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_sppboacfsccf = WindFunc2("b_info_sppboacfsccf", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

' 2025/04/16
'现金股息除权日 ,hks_ev_Exdate
Function hks_ev_Exdate(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_ev_Exdate = WindFunc2("hks_ev_exdate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'现金股息派息日 ,hks_ev_PayDate
Function hks_ev_PayDate(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_ev_PayDate = WindFunc2("hks_ev_paydate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(TRADEDATE_), optionalParams)
End Function

' 2024/04/30
'Wind ESG评级日期 ,s_esg_ratingdate_wind
Function s_esg_ratingdate_wind(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_esg_ratingdate_wind = WindFunc2("s_esg_ratingdate_wind", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'累计扩募发售金额 ,f_reits_cumexpvalue
Function f_reits_cumexpvalue(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_reits_cumexpvalue = WindFunc2("f_reits_cumexpvalue", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'累计扩募发售份额 ,f_reits_cumexpshare
Function f_reits_cumexpshare(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_reits_cumexpshare = WindFunc2("f_reits_cumexpshare", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'区间最高主体评级 ,b_info_pq_highestcreditrating
Function b_info_pq_highestcreditrating(WINDCODE_ As Variant, StartDate_ As Variant, DATE_ As Variant, RATINGAGENCY_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_pq_highestcreditrating = WindFunc2("b_info_pq_highestcreditrating", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(StartDate_), GetValidDate(DATE_), RATINGAGENCY_, optionalParams)
End Function

'区间最低主体评级 ,b_info_pq_lowestcreditrating
Function b_info_pq_lowestcreditrating(WINDCODE_ As Variant, StartDate_ As Variant, DATE_ As Variant, RATINGAGENCY_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_pq_lowestcreditrating = WindFunc2("b_info_pq_lowestcreditrating", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(StartDate_), GetValidDate(DATE_), RATINGAGENCY_, optionalParams)
End Function

'是否专精特新企业(支持历史) ,s_info_zjtxornot1
Function s_info_zjtxornot1(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_info_zjtxornot1 = WindFunc2("s_info_zjtxornot1", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'是否企业本身为专精特新(支持历史) ,s_info_zjtxitselfornot1
Function s_info_zjtxitselfornot1(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_info_zjtxitselfornot1 = WindFunc2("s_info_zjtxitselfornot1", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'是否企业的参控股公司为专精特新企业(支持历史) ,s_info_ckgzjtxornot1
Function s_info_ckgzjtxornot1(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_info_ckgzjtxornot1 = WindFunc2("s_info_ckgzjtxornot1", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'发债主体历史信用等级(指定机构) ,b_info_issuerhisrating
Function b_info_issuerhisrating(WINDCODE_ As Variant, RATINGAGENCY_ As String, DEALDATE_ As Variant, RatedCompanyType_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_issuerhisrating = WindFunc2("b_info_issuerhisrating", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), RATINGAGENCY_, GetValidDate(DEALDATE_), RatedCompanyType_, optionalParams)
End Function

'管理人员工认购份额 ,f_staff_sub_shares
Function f_staff_sub_shares(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_staff_sub_shares = WindFunc2("f_staff_sub_shares", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'管理人员工认购比例 ,f_staff_sub_ratio
Function f_staff_sub_ratio(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_staff_sub_ratio = WindFunc2("f_staff_sub_ratio", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'管理人认购份额 ,f_mgmt_sub_shares
Function f_mgmt_sub_shares(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_mgmt_sub_shares = WindFunc2("f_mgmt_sub_shares", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'管理人认购比例 ,f_mgmt_sub_ratio
Function f_mgmt_sub_ratio(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_mgmt_sub_ratio = WindFunc2("f_mgmt_sub_ratio", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'证监会接收境外发行材料日期 ,hks_ipo_acpdt
Function hks_ipo_acpdt(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_ipo_acpdt = WindFunc2("hks_ipo_acpdt", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), optionalParams)
End Function

'证监会境外发行备案日期 ,hks_ipo_findt
Function hks_ipo_findt(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_ipo_findt = WindFunc2("hks_ipo_findt", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), optionalParams)
End Function

'特殊剩余期限说明(最近行权日) ,b_info_termnote2
Function b_info_termnote2(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_termnote2 = WindFunc2("b_info_termnote2", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'2025/05/07
'应交税费-环境保护税 ,s_stmnote_txpe
Function s_stmnote_txpe(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_txpe = WindFunc2("s_stmnote_txpe", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'手续费及佣金收入:证券经纪业务:代理买卖证券业务 ,s_stmnote_sec_security
Function s_stmnote_sec_security(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_sec_security = WindFunc2("s_stmnote_sec_security", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'2025/05/09
'现金分红总额 ,hks_div_accmdivrpt
Function hks_div_accmdivrpt(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_div_accmdivrpt = WindFunc2("hks_div_accmdivrpt", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'保险服务收入 ,s_stm07_is_inssvcincome
Function s_stm07_is_inssvcincome(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stm07_is_inssvcincome = WindFunc2("s_stm07_is_inssvcincome", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'单季度.保险服务收入 ,s_qstm07_is_inssvcincome
Function s_qstm07_is_inssvcincome(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_qstm07_is_inssvcincome = WindFunc2("s_qstm07_is_inssvcincome", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

' 2025/05/13
'周成交额(币种转换) ,hks_wq_amount
Function hks_wq_amount(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_wq_amount = WindFunc2("hks_wq_amount", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'月成交额(币种转换) ,hks_mq_amount
Function hks_mq_amount(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_mq_amount = WindFunc2("hks_mq_amount", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'年成交额(币种转换) ,hks_yq_amount
Function hks_yq_amount(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_yq_amount = WindFunc2("hks_yq_amount", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'区间日均成交额(币种转换) ,hks_pq_avgamount1
Function hks_pq_avgamount1(WINDCODE_ As Variant, StartDate_ As Variant, DATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_pq_avgamount1 = WindFunc2("hks_pq_avgamount1", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(StartDate_), GetValidDate(DATE_), optionalParams)
End Function

'发行人首次发债日 ,b_info_bissuingdate
Function b_info_bissuingdate(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_bissuingdate = WindFunc2("b_info_bissuingdate", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'信用减值损失-合计 ,s_stmnote_ciltotal
Function s_stmnote_ciltotal(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_ciltotal = WindFunc2("s_stmnote_ciltotal", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'应收账款减值损失 ,s_stmnote_cil_1
Function s_stmnote_cil_1(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_cil_1 = WindFunc2("s_stmnote_cil_1", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'应收票据减值损失 ,s_stmnote_cil_2
Function s_stmnote_cil_2(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_cil_2 = WindFunc2("s_stmnote_cil_2", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'债权投资减值损失 ,s_stmnote_cil_3
Function s_stmnote_cil_3(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_cil_3 = WindFunc2("s_stmnote_cil_3", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'其他债权投资减值损失 ,s_stmnote_cil_4
Function s_stmnote_cil_4(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_cil_4 = WindFunc2("s_stmnote_cil_4", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'其他应收款减值损失 ,s_stmnote_cil_5
Function s_stmnote_cil_5(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_cil_5 = WindFunc2("s_stmnote_cil_5", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'长期应收款减值损失 ,s_stmnote_cil_6
Function s_stmnote_cil_6(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_cil_6 = WindFunc2("s_stmnote_cil_6", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'期货公司会员期货开仓限额 ,fut_info_oplimit_ftcom
Function fut_info_oplimit_ftcom(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_info_oplimit_ftcom = WindFunc2("fut_info_oplimit_ftcom", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'非期货公司会员期货开仓限额 ,fut_info_oplimit_nonft
Function fut_info_oplimit_nonft(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_info_oplimit_nonft = WindFunc2("fut_info_oplimit_nonft", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'期货公司客户期货开仓限额 ,fut_info_oplimit_client
Function fut_info_oplimit_client(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_info_oplimit_client = WindFunc2("fut_info_oplimit_client", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'证券全称提取Wind代码 ,fullname_windcode
Function fullname_windcode(FullName As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fullname_windcode = WindFunc2("fullname_windcode", 1, 1, FullName, optionalParams, Null, Null, Null, Null, Null)
End Function

'数据资源_账面价值 ,s_stmnote_dataresources
Function s_stmnote_dataresources(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_dataresources = WindFunc2("s_stmnote_dataresources", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'2025/05/16
'所属概念板块 ,b_info_concept
Function b_info_concept(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_concept = WindFunc2("b_info_concept", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'2025/05/21
'金融工具持有期间的投资收益 ,s_stmnote_invincome_17
Function s_stmnote_invincome_17(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_invincome_17 = WindFunc2("s_stmnote_invincome_17", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'债权投资在持有期间的投资收益 ,s_stmnote_invincome_18
Function s_stmnote_invincome_18(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_invincome_18 = WindFunc2("s_stmnote_invincome_18", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'其他债权投资在持有期间的投资收益 ,s_stmnote_invincome_19
Function s_stmnote_invincome_19(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_invincome_19 = WindFunc2("s_stmnote_invincome_19", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'其他权益工具投资在持有期间的投资收益 ,s_stmnote_invincome_20
Function s_stmnote_invincome_20(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_invincome_20 = WindFunc2("s_stmnote_invincome_20", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'其他非流动金融资产在持有期间的投资收益 ,s_stmnote_invincome_21
Function s_stmnote_invincome_21(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_invincome_21 = WindFunc2("s_stmnote_invincome_21", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'处置金融工具取得的投资收益 ,s_stmnote_invincome_22
Function s_stmnote_invincome_22(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_invincome_22 = WindFunc2("s_stmnote_invincome_22", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'处置债权投资取得的投资收益 ,s_stmnote_invincome_23
Function s_stmnote_invincome_23(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_invincome_23 = WindFunc2("s_stmnote_invincome_23", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'处置其他债权投资取得的投资收益 ,s_stmnote_invincome_24
Function s_stmnote_invincome_24(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_invincome_24 = WindFunc2("s_stmnote_invincome_24", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'处置其他权益工具投资取得的投资收益 ,s_stmnote_invincome_25
Function s_stmnote_invincome_25(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_invincome_25 = WindFunc2("s_stmnote_invincome_25", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'处置其他非流动金融资产取得的投资收益 ,s_stmnote_invincome_26
Function s_stmnote_invincome_26(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_invincome_26 = WindFunc2("s_stmnote_invincome_26", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'贷款余额_中长期公司类贷款 ,s_stmnote_bank_850
Function s_stmnote_bank_850(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_bank_850 = WindFunc2("s_stmnote_bank_850", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'不良贷款余额_中长期公司类贷款 ,s_stmnote_bank_851
Function s_stmnote_bank_851(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_bank_851 = WindFunc2("s_stmnote_bank_851", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'不良贷款率_中长期公司类贷款 ,s_stmnote_bank_852
Function s_stmnote_bank_852(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_bank_852 = WindFunc2("s_stmnote_bank_852", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'贷款平均余额_中长期公司类贷款 ,s_stmnote_bank_853
Function s_stmnote_bank_853(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_bank_853 = WindFunc2("s_stmnote_bank_853", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'贷款利息收入_中长期公司类贷款 ,s_stmnote_bank_854
Function s_stmnote_bank_854(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_bank_854 = WindFunc2("s_stmnote_bank_854", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'贷款平均收益率_中长期公司类贷款 ,s_stmnote_bank_855
Function s_stmnote_bank_855(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_bank_855 = WindFunc2("s_stmnote_bank_855", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'贷款余额_短期公司类贷款 ,s_stmnote_bank_856
Function s_stmnote_bank_856(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_bank_856 = WindFunc2("s_stmnote_bank_856", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'不良贷款余额_短期公司类贷款 ,s_stmnote_bank_857
Function s_stmnote_bank_857(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_bank_857 = WindFunc2("s_stmnote_bank_857", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'不良贷款率_短期公司类贷款 ,s_stmnote_bank_858
Function s_stmnote_bank_858(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_bank_858 = WindFunc2("s_stmnote_bank_858", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'贷款平均余额_短期公司类贷款 ,s_stmnote_bank_859
Function s_stmnote_bank_859(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_bank_859 = WindFunc2("s_stmnote_bank_859", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'贷款利息收入_短期公司类贷款 ,s_stmnote_bank_860
Function s_stmnote_bank_860(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_bank_860 = WindFunc2("s_stmnote_bank_860", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'贷款平均收益率_短期公司类贷款 ,s_stmnote_bank_861
Function s_stmnote_bank_861(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_bank_861 = WindFunc2("s_stmnote_bank_861", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'借新还旧募资金额 ,b_info_fuamtnewbrwn
Function b_info_fuamtnewbrwn(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_fuamtnewbrwn = WindFunc2("b_info_fuamtnewbrwn", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'偿还有息债务募资金额 ,b_info_fuamtrepibdb
Function b_info_fuamtrepibdb(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_fuamtrepibdb = WindFunc2("b_info_fuamtrepibdb", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'补充流动资金募资金额 ,b_info_fuamtspmwkcpt
Function b_info_fuamtspmwkcpt(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_fuamtspmwkcpt = WindFunc2("b_info_fuamtspmwkcpt", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'项目建设募资金额 ,b_info_fuamtprojcnstr
Function b_info_fuamtprojcnstr(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_fuamtprojcnstr = WindFunc2("b_info_fuamtprojcnstr", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

' 2025/05/29
'流通股东通过融资融券持股数 ,s_holder_liqmrgnsrt
Function s_holder_liqmrgnsrt(WINDCODE_ As Variant, DEALDATE_ As Variant, TopN_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_holder_liqmrgnsrt = WindFunc2("s_holder_liqmrgnsrt", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(DEALDATE_), TopN_, optionalParams)
End Function

'ETF投资范围分类 ,f_eft_invsttype
Function f_eft_invsttype(WINDCODE_ As Variant, FundGroup_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_eft_invsttype = WindFunc2("f_eft_invsttype", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), FundGroup_, optionalParams)
End Function

'境外人身再保险业务:分保费收入 ,s_stmnote_olrinsur
Function s_stmnote_olrinsur(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_olrinsur = WindFunc2("s_stmnote_olrinsur", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'境外人身再保险业务:分保费收入(同比增长率) ,s_stmnote_olrinsuryoy
Function s_stmnote_olrinsuryoy(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_olrinsuryoy = WindFunc2("s_stmnote_olrinsuryoy", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'境外储蓄型再保险业务:分保费收入 ,s_stmnote_osrinsur
Function s_stmnote_osrinsur(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_osrinsur = WindFunc2("s_stmnote_osrinsur", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'境外储蓄型再保险业务:分保费收入(同比增长率) ,s_stmnote_osrinsuryoy
Function s_stmnote_osrinsuryoy(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_osrinsuryoy = WindFunc2("s_stmnote_osrinsuryoy", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'其他境外业务:分保费收入 ,s_stmnote_otherobsin
Function s_stmnote_otherobsin(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_otherobsin = WindFunc2("s_stmnote_otherobsin", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'其他境外业务:分保费收入(同比增长率) ,s_stmnote_otherobsinyoy
Function s_stmnote_otherobsinyoy(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_otherobsinyoy = WindFunc2("s_stmnote_otherobsinyoy", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'区间回撤(相对前期高点) ,f_risk_drawdown
Function f_risk_drawdown(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_risk_drawdown = WindFunc2("f_risk_drawdown", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(StartDate_), GetValidDate(EndDate_), optionalParams)
End Function

'发生额-结构性存款自有资金 ,s_stmnote_cfm1
Function s_stmnote_cfm1(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_cfm1 = WindFunc2("s_stmnote_cfm1", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'发生额-结构性存款募集资金 ,s_stmnote_cfm2
Function s_stmnote_cfm2(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_cfm2 = WindFunc2("s_stmnote_cfm2", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'虚实盘比(合约) ,fut_ra_coposiware
Function fut_ra_coposiware(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_ra_coposiware = WindFunc2("fut_ra_coposiware", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'虚实盘比(品种) ,fut_ra_vaposiware
Function fut_ra_vaposiware(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_ra_vaposiware = WindFunc2("fut_ra_vaposiware", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'ICE棉花未点价买单 ,fut_oi_unpribu
Function fut_oi_unpribu(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_oi_unpribu = WindFunc2("fut_oi_unpribu", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'ICE棉花未点价卖单 ,fut_oi_unprise
Function fut_oi_unprise(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_oi_unprise = WindFunc2("fut_oi_unprise", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'期货公司会员持仓限额 ,fut_limit_futu
Function fut_limit_futu(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_limit_futu = WindFunc2("fut_limit_futu", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'非期货公司会员持仓限额 ,fut_limit_nonfu
Function fut_limit_nonfu(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_limit_nonfu = WindFunc2("fut_limit_nonfu", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'客户持仓限额 ,fut_limit_cust
Function fut_limit_cust(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_limit_cust = WindFunc2("fut_limit_cust", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'自然人客户持仓限额 ,fut_limit_indi
Function fut_limit_indi(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_limit_indi = WindFunc2("fut_limit_indi", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'2025/06/04
'证监会基金分类 ,f_info_csrctype
Function f_info_csrctype(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_csrctype = WindFunc2("f_info_csrctype", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'研发费用(TTM) ,s_fa_rde_ttm
Function s_fa_rde_ttm(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_fa_rde_ttm = WindFunc2("s_fa_rde_ttm", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'互认基金境内代理人 ,f_info_domesticagent
Function f_info_domesticagent(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_domesticagent = WindFunc2("f_info_domesticagent", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'基金主代码(官方) ,f_info_fundmaincodeofficial
Function f_info_fundmaincodeofficial(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_fundmaincodeofficial = WindFunc2("f_info_fundmaincodeofficial", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'普惠型小微企业贷款余额 ,s_esg_pplb_wind
Function s_esg_pplb_wind(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_esg_pplb_wind = WindFunc2("s_esg_pplb_wind", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'REITs运营管理统筹机构 ,f_info_reitsoca
Function f_info_reitsoca(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_reitsoca = WindFunc2("f_info_reitsoca", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'REITs运营管理实施机构 ,f_info_reitsoia
Function f_info_reitsoia(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_reitsoia = WindFunc2("f_info_reitsoia", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'2025/06/05
'期权中价隐含波动率 ,w_anal_mid_impliedvol
Function w_anal_mid_impliedvol(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_anal_mid_impliedvol = WindFunc2("w_anal_mid_impliedvol", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'假期顺延天数 ,b_info_deferraldays
Function b_info_deferraldays(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_deferraldays = WindFunc2("b_info_deferraldays", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'下一行权日 ,b_anal_nextexercisedate
Function b_anal_nextexercisedate(WINDCODE_ As Variant, DEALDATE_ As Variant, TYPE_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_anal_nextexercisedate = WindFunc2("b_anal_nextexercisedate", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_), TYPE_, optionalParams)
End Function

'2025/06/12
'期末剩余资产池借款人户数 ,b_abs_endborrower
Function b_abs_endborrower(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_abs_endborrower = WindFunc2("b_abs_endborrower", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_), optionalParams)
End Function

'不良ABS期末本息余额 ,b_abs_endnplbal
Function b_abs_endnplbal(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_abs_endnplbal = WindFunc2("b_abs_endnplbal", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_), optionalParams)
End Function

'不良AB期间合计本息回收金额 ,b_abs_recoverycash
Function b_abs_recoverycash(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_abs_recoverycash = WindFunc2("b_abs_recoverycash", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_), optionalParams)
End Function

'证券简称提取Wind代码(可选交易所) ,to_windcode1
Function to_windcode1(SECNAME_ As String, ExchangeType_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    to_windcode1 = WindFunc2("to_windcode1", 2, 1, SECNAME_, ExchangeType_, optionalParams)
End Function

'研发投入资本化的比重 ,s_stmnote_rdexp_pct
Function s_stmnote_rdexp_pct(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_rdexp_pct = WindFunc2("s_stmnote_rdexp_pct", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'2025/06/16
'交易代码转Wind代码 ,code_windcode
Function code_windcode(stock As String, ExchangeType_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    code_windcode = WindFunc2("code_windcode", 2, 1, stock, ExchangeType_, optionalParams)
End Function

'实际分配金额(本期) ,f_anal_reits_actdist
Function f_anal_reits_actdist(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_anal_reits_actdist = WindFunc2("f_anal_reits_actdist", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'单位实际分配金额(本期) ,f_anal_reits_unitactdist
Function f_anal_reits_unitactdist(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_anal_reits_unitactdist = WindFunc2("f_anal_reits_unitactdist", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'单季度.实际分配金额(本期) ,f_qanal_reits_actdist
Function f_qanal_reits_actdist(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_qanal_reits_actdist = WindFunc2("f_qanal_reits_actdist", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'单季度.实际分配金额(本年累计) ,f_qanal_reits_cumactdist
Function f_qanal_reits_cumactdist(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_qanal_reits_cumactdist = WindFunc2("f_qanal_reits_cumactdist", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'单季度.单位实际分配金额(本期) ,f_qanal_reits_unitactdist
Function f_qanal_reits_unitactdist(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_qanal_reits_unitactdist = WindFunc2("f_qanal_reits_unitactdist", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'单季度.单位实际分配金额(本年累计) ,f_qanal_reits_unitcumactdist
Function f_qanal_reits_unitcumactdist(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_qanal_reits_unitcumactdist = WindFunc2("f_qanal_reits_unitcumactdist", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'最优报买价 ,w_dq_quote_bid
Function w_dq_quote_bid(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_dq_quote_bid = WindFunc2("w_dq_quote_bid", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'最优报卖价 ,w_dq_quote_ask
Function w_dq_quote_ask(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_dq_quote_ask = WindFunc2("w_dq_quote_ask", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'最优报中价 ,w_dq_quote_mid
Function w_dq_quote_mid(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_dq_quote_mid = WindFunc2("w_dq_quote_mid", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'主营构成(按销售模式)-项目名称 ,s_segment_sm_item
Function s_segment_sm_item(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_segment_sm_item = WindFunc2("s_segment_sm_item", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TopN_, optionalParams)
End Function

'主营构成(按销售模式)-项目收入 ,s_segment_sm_sales
Function s_segment_sm_sales(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_segment_sm_sales = WindFunc2("s_segment_sm_sales", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TopN_, optionalParams)
End Function

'主营构成(按销售模式)-项目成本 ,s_segment_sm_cost
Function s_segment_sm_cost(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_segment_sm_cost = WindFunc2("s_segment_sm_cost", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TopN_, optionalParams)
End Function

'主营构成(按销售模式)-项目毛利 ,s_segment_sm_profit
Function s_segment_sm_profit(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_segment_sm_profit = WindFunc2("s_segment_sm_profit", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TopN_, optionalParams)
End Function

'主营构成(按销售模式)-项目毛利率 ,s_segment_sm_gpmargin
Function s_segment_sm_gpmargin(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_segment_sm_gpmargin = WindFunc2("s_segment_sm_gpmargin", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TopN_, optionalParams)
End Function

'价值状态 ,w_info_moneyness
Function w_info_moneyness(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_info_moneyness = WindFunc2("w_info_moneyness", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'标的品种代码 ,w_info_undly_variety
Function w_info_undly_variety(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_info_undly_variety = WindFunc2("w_info_undly_variety", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), optionalParams)
End Function

'证券类型(期权用) ,w_info_op_cat
Function w_info_op_cat(WINDCODE_ As Variant, Level_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_info_op_cat = WindFunc2("w_info_op_cat", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), Level_, optionalParams)
End Function

' 2025/06/17
'实际控制人持股比例 ,s_controller_pct
Function s_controller_pct(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_controller_pct = WindFunc2("s_controller_pct", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(DEALDATE_), optionalParams)
End Function

'品种隐含波动率曲面(按价值状态) ,w_info_m_vol_surface
Function w_info_m_vol_surface(WINDCODE_ As Variant, TRADEDATE_ As Variant, Moneyness As String, Term_ As String, Construction As String, Exercisetype As String, Multipliertype As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_info_m_vol_surface = WindFunc2("w_info_m_vol_surface", 7, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), Moneyness, Term_, Construction, Exercisetype, Multipliertype, optionalParams)
End Function

' 2025/06/18
'预测PS ,s_val_estps

' 2025/06/19
'穿透信用主体中文简称 ,b_abs_penetrateactrualdebtor_abbr
Function b_abs_penetrateactrualdebtor_abbr(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_abs_penetrateactrualdebtor_abbr = WindFunc2("b_abs_penetrateactrualdebtor_abbr", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'债务主体中文简称 ,b_info_issuer_abbr
Function b_info_issuer_abbr(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_issuer_abbr = WindFunc2("b_info_issuer_abbr", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'2025/06/24
'条件VaR ,f_risk_cvar
Function f_risk_cvar(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_risk_cvar = WindFunc2("f_risk_cvar", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(StartDate_), GetValidDate(EndDate_), optionalParams)
End Function

'涨跌(收盘价) ,fut_dq_change_close
Function fut_dq_change_close(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_dq_change_close = WindFunc2("fut_dq_change_close", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'2025/06/26
'发行人金融机构类型 ,b_info_fintyothbi
Function b_info_fintyothbi(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_fintyothbi = WindFunc2("b_info_fintyothbi", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'2025/06/26
'期权交易手续费 ,w_info_tradefee
Function w_info_tradefee(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_info_tradefee = WindFunc2("w_info_tradefee", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(DEALDATE_), optionalParams)
End Function

'期权平今手续费 ,w_info_dailyclosefee
Function w_info_dailyclosefee(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_info_dailyclosefee = WindFunc2("w_info_dailyclosefee", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(DEALDATE_), optionalParams)
End Function

'期权套保手续费 ,w_info_hedgefee
Function w_info_hedgefee(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_info_hedgefee = WindFunc2("w_info_hedgefee", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(DEALDATE_), optionalParams)
End Function

'期权行权履约手续费 ,w_info_exercisefee
Function w_info_exercisefee(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_info_exercisefee = WindFunc2("w_info_exercisefee", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(DEALDATE_), optionalParams)
End Function

'2025/06/30
'全部持股平均市盈率 ,f_allstock_pe
Function f_allstock_pe(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_allstock_pe = WindFunc2("f_allstock_pe", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'全部持股平均市净率 ,f_allstock_pb
Function f_allstock_pb(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_allstock_pb = WindFunc2("f_allstock_pb", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'所属基金概念类别 ,f_info_concepttype
Function f_info_concepttype(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_concepttype = WindFunc2("f_info_concepttype", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'剩余期限(每个行权日) ,b_info_termnote3
Function b_info_termnote3(WINDCODE_ As Variant, Cycle_ As Integer, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_termnote3 = WindFunc2("b_info_termnote3", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Cycle_, GetValidDate(TRADEDATE_), optionalParams)
End Function

'剩余期限(下一行权日) ,b_info_termnote4
Function b_info_termnote4(WINDCODE_ As Variant, Cycle_ As Integer, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_termnote4 = WindFunc2("b_info_termnote4", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Cycle_, GetValidDate(TRADEDATE_), optionalParams)
End Function

' 2025/07/02
'其他短期薪酬:本期增加 ,s_stmnote_stoem_add
Function s_stmnote_stoem_add(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_stoem_add = WindFunc2("s_stmnote_stoem_add", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'其他短期薪酬:期初余额 ,s_stmnote_stoem_sb
Function s_stmnote_stoem_sb(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_stoem_sb = WindFunc2("s_stmnote_stoem_sb", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'其他短期薪酬:期末余额 ,s_stmnote_stoem_eb
Function s_stmnote_stoem_eb(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_stoem_eb = WindFunc2("s_stmnote_stoem_eb", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'其他短期薪酬:本期减少 ,s_stmnote_stoem_de
Function s_stmnote_stoem_de(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_stoem_de = WindFunc2("s_stmnote_stoem_de", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'企业年金缴费:本期增加 ,s_stmnote_cpc_add
Function s_stmnote_cpc_add(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_cpc_add = WindFunc2("s_stmnote_cpc_add", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'企业年金缴费:期初余额 ,s_stmnote_cpc_sb
Function s_stmnote_cpc_sb(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_cpc_sb = WindFunc2("s_stmnote_cpc_sb", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'企业年金缴费:期末余额 ,s_stmnote_cpc_eb
Function s_stmnote_cpc_eb(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_cpc_eb = WindFunc2("s_stmnote_cpc_eb", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'企业年金缴费:本期减少 ,s_stmnote_cpc_de
Function s_stmnote_cpc_de(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_cpc_de = WindFunc2("s_stmnote_cpc_de", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'调整后表内外资产余额 ,s_stmnote_bank_alb
Function s_stmnote_bank_alb(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_bank_alb = WindFunc2("s_stmnote_bank_alb", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'存量债券余额(按发行方式) ,b_fina_totalamount_meth
Function b_fina_totalamount_meth(WINDCODE_ As Variant, BondType_ As Integer, DEALDATE_ As Variant, Issue_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_fina_totalamount_meth = WindFunc2("b_fina_totalamount_meth", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), BondType_, GetValidDate(DEALDATE_), Issue_, optionalParams)
End Function

'应付账款周转天数(整体法) ,sec_fa_apturndays_overall_chn
Function sec_fa_apturndays_overall_chn(REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    sec_fa_apturndays_overall_chn = WindFunc2("sec_fa_apturndays_overall_chn", 1, 1, GetValidDate(REPORTDATE_), optionalParams)
End Function

'应付账款周转天数(算术平均) ,sec_fa_apturndays_avg_chn
Function sec_fa_apturndays_avg_chn(REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    sec_fa_apturndays_avg_chn = WindFunc2("sec_fa_apturndays_avg_chn", 1, 1, GetValidDate(REPORTDATE_), optionalParams)
End Function

'应付账款周转天数(整体法) ,sec_fa_apturndays_overall_glb
Function sec_fa_apturndays_overall_glb(REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    sec_fa_apturndays_overall_glb = WindFunc2("sec_fa_apturndays_overall_glb", 1, 1, GetValidDate(REPORTDATE_), optionalParams)
End Function

'应付账款周转天数(算术平均) ,sec_fa_apturndays_avg_glb
Function sec_fa_apturndays_avg_glb(REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    sec_fa_apturndays_avg_glb = WindFunc2("sec_fa_apturndays_avg_glb", 1, 1, GetValidDate(REPORTDATE_), optionalParams)
End Function

'2025/07/03
'龙虎榜净买入额 ,s_abnormaltrade_netbuy
Function s_abnormaltrade_netbuy(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_abnormaltrade_netbuy = WindFunc2("s_abnormaltrade_netbuy", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'是否含权债(支持历史) ,b_info_embeddedopt_his
Function b_info_embeddedopt_his(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_embeddedopt_his = WindFunc2("b_info_embeddedopt_his", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_), optionalParams)
End Function

'2025/07/09
'同业资产 ,s_stmnote_bank_ibasst
Function s_stmnote_bank_ibasst(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_bank_ibasst = WindFunc2("s_stmnote_bank_ibasst", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'同业负债 ,s_stmnote_bank_ibliabty
Function s_stmnote_bank_ibliabty(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_bank_ibliabty = WindFunc2("s_stmnote_bank_ibliabty", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'同业资产占比 ,s_stmnote_bank_ibasstpct
Function s_stmnote_bank_ibasstpct(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_bank_ibasstpct = WindFunc2("s_stmnote_bank_ibasstpct", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'同业负债占比 ,s_stmnote_bank_ibliabtypct
Function s_stmnote_bank_ibliabtypct(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_bank_ibliabtypct = WindFunc2("s_stmnote_bank_ibliabtypct", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'单季度.主营构成(按产品)-项目名称 ,hks_ssbpit
Function hks_ssbpit(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_ssbpit = WindFunc2("hks_ssbpit", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(REPORTDATE_), TopN_, optionalParams)
End Function

'单季度.主营构成(按产品)-项目收入 ,hks_ssbpre
Function hks_ssbpre(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_ssbpre = WindFunc2("hks_ssbpre", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(REPORTDATE_), TopN_, optionalParams)
End Function

'单季度.主营构成(按产品)-项目成本 ,hks_ssbpco
Function hks_ssbpco(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_ssbpco = WindFunc2("hks_ssbpco", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(REPORTDATE_), TopN_, optionalParams)
End Function

'单季度.主营构成(按产品)-项目毛利 ,hks_ssbpgp
Function hks_ssbpgp(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_ssbpgp = WindFunc2("hks_ssbpgp", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(REPORTDATE_), TopN_, optionalParams)
End Function

'单季度.主营构成(按产品)-项目毛利率 ,hks_ssbpgpm
Function hks_ssbpgpm(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_ssbpgpm = WindFunc2("hks_ssbpgpm", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(REPORTDATE_), TopN_, optionalParams)
End Function

'单季度.主营构成(按地区)-项目名称 ,hks_ssbrit
Function hks_ssbrit(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_ssbrit = WindFunc2("hks_ssbrit", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(REPORTDATE_), TopN_, optionalParams)
End Function

'单季度.主营构成(按地区)-项目收入 ,hks_ssbrre
Function hks_ssbrre(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_ssbrre = WindFunc2("hks_ssbrre", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(REPORTDATE_), TopN_, optionalParams)
End Function

'单季度.主营构成(按地区)-项目成本 ,hks_ssbrco
Function hks_ssbrco(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_ssbrco = WindFunc2("hks_ssbrco", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(REPORTDATE_), TopN_, optionalParams)
End Function

'单季度.主营构成(按地区)-项目毛利 ,hks_ssbrgp
Function hks_ssbrgp(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_ssbrgp = WindFunc2("hks_ssbrgp", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(REPORTDATE_), TopN_, optionalParams)
End Function

'单季度.主营构成(按地区)-项目毛利率 ,hks_ssbrgpm
Function hks_ssbrgpm(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_ssbrgpm = WindFunc2("hks_ssbrgpm", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(REPORTDATE_), TopN_, optionalParams)
End Function

'公募基金资产管理业务收入 ,s_stmnote_assetmanage_inc_m
Function s_stmnote_assetmanage_inc_m(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_assetmanage_inc_m = WindFunc2("s_stmnote_assetmanage_inc_m", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'清算机构 ,b_info_clearing
Function b_info_clearing(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_clearing = WindFunc2("b_info_clearing", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'是否科创债 ,b_info_scitechbondornot
Function b_info_scitechbondornot(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_scitechbondornot = WindFunc2("b_info_scitechbondornot", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'内控_审计费用 ,s_stmnote_inaudit_cost
Function s_stmnote_inaudit_cost(WINDCODE_ As Variant, REPORTDATE_ As Variant, Zone_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_inaudit_cost = WindFunc2("s_stmnote_inaudit_cost", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), Zone_, optionalParams)
End Function

'前五大股东持股比例合计 ,s_holder_sumt5pct
Function s_holder_sumt5pct(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_holder_sumt5pct = WindFunc2("s_holder_sumt5pct", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'前五大股东持股数量合计 ,s_holder_sumt5quantity
Function s_holder_sumt5quantity(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_holder_sumt5quantity = WindFunc2("s_holder_sumt5quantity", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'前十大股东持股比例合计 ,s_holder_sumt10pct
Function s_holder_sumt10pct(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_holder_sumt10pct = WindFunc2("s_holder_sumt10pct", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'前十大股东持股数量合计 ,s_holder_sumt10quantity
Function s_holder_sumt10quantity(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_holder_sumt10quantity = WindFunc2("s_holder_sumt10quantity", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

' 2025/07/16
'买卖债券差价收入-卖出债券(债转股及债券到期兑付)成交总额 ,f_bndinv_bndamount
Function f_bndinv_bndamount(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_bndinv_bndamount = WindFunc2("f_bndinv_bndamount", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'买卖债券差价收入-卖出债券(债转股及债券到期兑付)成本总额 ,f_bndinv_bndcost
Function f_bndinv_bndcost(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_bndinv_bndcost = WindFunc2("f_bndinv_bndcost", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'买卖债券差价收入-应计利息总额 ,f_bndinv_accrintamount
Function f_bndinv_accrintamount(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_bndinv_accrintamount = WindFunc2("f_bndinv_accrintamount", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'买卖债券差价收入-交易费用 ,f_bndinv_transcost
Function f_bndinv_transcost(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_bndinv_transcost = WindFunc2("f_bndinv_transcost", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'买卖债券差价收入-买卖债券差价收入 ,f_bndinv_spread
Function f_bndinv_spread(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_bndinv_spread = WindFunc2("f_bndinv_spread", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'存款利息收入-活期存款利息收入 ,f_stm_is_dd
Function f_stm_is_dd(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_stm_is_dd = WindFunc2("f_stm_is_dd", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'存款利息收入-定期存款利息收入 ,f_stm_is_td
Function f_stm_is_td(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_stm_is_td = WindFunc2("f_stm_is_td", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'存款利息收入-其他存款利息收入 ,f_stm_is_od
Function f_stm_is_od(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_stm_is_od = WindFunc2("f_stm_is_od", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'存款利息收入-结算备付金利息收入 ,f_stm_is_sr
Function f_stm_is_sr(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_stm_is_sr = WindFunc2("f_stm_is_sr", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'存款利息收入-其他 ,f_stm_is_iiod
Function f_stm_is_iiod(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_stm_is_iiod = WindFunc2("f_stm_is_iiod", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'存款利息收入-合计 ,f_stm_is_iid
Function f_stm_is_iid(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_stm_is_iid = WindFunc2("f_stm_is_iid", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'基金银行存款-活期存款 ,f_prt_bankdeposit_dd
Function f_prt_bankdeposit_dd(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_bankdeposit_dd = WindFunc2("f_prt_bankdeposit_dd", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'基金银行存款-活期存款(本金) ,f_prt_bankdeposit_ddp
Function f_prt_bankdeposit_ddp(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_bankdeposit_ddp = WindFunc2("f_prt_bankdeposit_ddp", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'基金银行存款-活期存款(应计利息) ,f_prt_bankdeposit_ddai
Function f_prt_bankdeposit_ddai(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_bankdeposit_ddai = WindFunc2("f_prt_bankdeposit_ddai", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'基金银行存款-活期存款(坏账准备) ,f_prt_bankdeposit_ddabd
Function f_prt_bankdeposit_ddabd(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_bankdeposit_ddabd = WindFunc2("f_prt_bankdeposit_ddabd", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'基金银行存款-定期存款 ,f_prt_bankdeposit_td
Function f_prt_bankdeposit_td(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_bankdeposit_td = WindFunc2("f_prt_bankdeposit_td", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'基金银行存款-定期存款(本金) ,f_prt_bankdeposit_tdp
Function f_prt_bankdeposit_tdp(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_bankdeposit_tdp = WindFunc2("f_prt_bankdeposit_tdp", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'基金银行存款-定期存款(应计利息) ,f_prt_bankdeposit_tdai
Function f_prt_bankdeposit_tdai(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_bankdeposit_tdai = WindFunc2("f_prt_bankdeposit_tdai", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'基金银行存款-定期存款(坏账准备) ,f_prt_bankdeposit_tdabd
Function f_prt_bankdeposit_tdabd(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_bankdeposit_tdabd = WindFunc2("f_prt_bankdeposit_tdabd", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'是否绿色通道审核程序挂牌 ,s_neeq_green
Function s_neeq_green(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_neeq_green = WindFunc2("s_neeq_green", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), optionalParams)
End Function

'基金银行存款-定期存款(存款期限1个月以内) ,f_prt_bankdeposit_omtd
Function f_prt_bankdeposit_omtd(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_bankdeposit_omtd = WindFunc2("f_prt_bankdeposit_omtd", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'基金银行存款-定期存款(存款期限1-3个月) ,f_prt_bankdeposit_tmtd
Function f_prt_bankdeposit_tmtd(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_bankdeposit_tmtd = WindFunc2("f_prt_bankdeposit_tmtd", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'基金银行存款-定期存款(存款期限3个月以上) ,f_prt_bankdeposit_ltd
Function f_prt_bankdeposit_ltd(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_bankdeposit_ltd = WindFunc2("f_prt_bankdeposit_ltd", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'基金银行存款-其他存款 ,f_prt_bankdeposit_fbd
Function f_prt_bankdeposit_fbd(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_bankdeposit_fbd = WindFunc2("f_prt_bankdeposit_fbd", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'基金银行存款-其他存款(本金) ,f_prt_bankdeposit_fbdp
Function f_prt_bankdeposit_fbdp(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_bankdeposit_fbdp = WindFunc2("f_prt_bankdeposit_fbdp", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'基金银行存款-其他存款(应计利息) ,f_prt_bankdeposit_fbdai
Function f_prt_bankdeposit_fbdai(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_bankdeposit_fbdai = WindFunc2("f_prt_bankdeposit_fbdai", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'基金银行存款-其他存款(坏账准备) ,f_prt_bankdeposit_fbdabd
Function f_prt_bankdeposit_fbdabd(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_bankdeposit_fbdabd = WindFunc2("f_prt_bankdeposit_fbdabd", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'基金银行存款-合计 ,f_prt_bankdeposit
Function f_prt_bankdeposit(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_bankdeposit = WindFunc2("f_prt_bankdeposit", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'持有现货代码 ,f_prt_topspotcode
Function f_prt_topspotcode(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_topspotcode = WindFunc2("f_prt_topspotcode", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), TopN, optionalParams)
End Function

'持有现货名称 ,f_prt_topspotname
Function f_prt_topspotname(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_topspotname = WindFunc2("f_prt_topspotname", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), TopN, optionalParams)
End Function

'持有现货市值 ,f_prt_topspotvalue
Function f_prt_topspotvalue(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_topspotvalue = WindFunc2("f_prt_topspotvalue", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), TopN, optionalParams)
End Function

'持有现货数量 ,f_prt_topspotamount
Function f_prt_topspotamount(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_topspotamount = WindFunc2("f_prt_topspotamount", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), TopN, optionalParams)
End Function

'贵金属投资收益-买卖贵金属差价收入 ,f_pmir_tradespread
Function f_pmir_tradespread(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_pmir_tradespread = WindFunc2("f_pmir_tradespread", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'贵金属投资收益-赎回差价收入 ,f_pmir_redeemspread
Function f_pmir_redeemspread(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_pmir_redeemspread = WindFunc2("f_pmir_redeemspread", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'贵金属投资收益-申购差价收入 ,f_pmir_subscribespread
Function f_pmir_subscribespread(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_pmir_subscribespread = WindFunc2("f_pmir_subscribespread", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'贵金属投资收益-合计 ,f_pmir_total
Function f_pmir_total(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_pmir_total = WindFunc2("f_pmir_total", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'买卖贵金属差价收入-卖出贵金属成交总额 ,f_pmirtradespread_totalamout
Function f_pmirtradespread_totalamout(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_pmirtradespread_totalamout = WindFunc2("f_pmirtradespread_totalamout", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'买卖贵金属差价收入-卖出贵金属成本总额 ,f_pmirtradespread_totcost
Function f_pmirtradespread_totcost(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_pmirtradespread_totcost = WindFunc2("f_pmirtradespread_totcost", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'买卖贵金属差价收入-交易费用 ,f_pmirtradespread_transcost
Function f_pmirtradespread_transcost(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_pmirtradespread_transcost = WindFunc2("f_pmirtradespread_transcost", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'买卖贵金属差价收入-合计 ,f_pmirtradespread_total
Function f_pmirtradespread_total(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_pmirtradespread_total = WindFunc2("f_pmirtradespread_total", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'贵金属赎回差价收入-赎回贵金属份额对价总额 ,f_pmirredeemspread_totalredempamt
Function f_pmirredeemspread_totalredempamt(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_pmirredeemspread_totalredempamt = WindFunc2("f_pmirredeemspread_totalredempamt", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'贵金属赎回差价收入-现金支付赎回款总额 ,f_pmirredeemspread_totalredempamtpic
Function f_pmirredeemspread_totalredempamtpic(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_pmirredeemspread_totalredempamtpic = WindFunc2("f_pmirredeemspread_totalredempamtpic", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'贵金属赎回差价收入-赎回贵金属成本总额 ,f_pmirredeemspread_totalredempcpm
Function f_pmirredeemspread_totalredempcpm(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_pmirredeemspread_totalredempcpm = WindFunc2("f_pmirredeemspread_totalredempcpm", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'贵金属赎回差价收入-交易费用 ,f_pmirredeemspread_transcost
Function f_pmirredeemspread_transcost(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_pmirredeemspread_transcost = WindFunc2("f_pmirredeemspread_transcost", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'贵金属赎回差价收入-合计 ,f_pmirredeemspread_total
Function f_pmirredeemspread_total(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_pmirredeemspread_total = WindFunc2("f_pmirredeemspread_total", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'是否ETF基金 ,f_info_etfornot
Function f_info_etfornot(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_etfornot = WindFunc2("f_info_etfornot", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'是否LOF基金 ,f_info_lofornot
Function f_info_lofornot(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_lofornot = WindFunc2("f_info_lofornot", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'是否ETF联接基金 ,f_info_etffeeder
Function f_info_etffeeder(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_etffeeder = WindFunc2("f_info_etffeeder", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'复权单位净值(前复权) ,f_nav_adjusted_b
Function f_nav_adjusted_b(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_nav_adjusted_b = WindFunc2("f_nav_adjusted_b", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'员工薪酬 ,s_fa_salary
Function s_fa_salary(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_fa_salary = WindFunc2("s_fa_salary", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), Year_, optionalParams)
End Function

'期权标的及到期日列表 ,w_info_udly_maturity
Function w_info_udly_maturity(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_info_udly_maturity = WindFunc2("w_info_udly_maturity", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), optionalParams)
End Function

' 2025/07/18
'基金经理(现任,按名次) ,f_info_fundmanager_rank
Function f_info_fundmanager_rank(WINDCODE_ As Variant, TopN As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_fundmanager_rank = WindFunc2("f_info_fundmanager_rank", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), TopN, optionalParams)
End Function

'募集资金专项账户余额 ,s_ipo_collection_bal
Function s_ipo_collection_bal(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_ipo_collection_bal = WindFunc2("s_ipo_collection_bal", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'在建工程 ,hks_stmnote_fa_1
Function hks_stmnote_fa_1(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_stmnote_fa_1 = WindFunc2("hks_stmnote_fa_1", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'Wind债券一级分类(2025) ,b_info_windl1type_1st
Function b_info_windl1type_1st(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_windl1type_1st = WindFunc2("b_info_windl1type_1st", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'Wind债券二级分类(2025) ,b_info_windl2type_1st
Function b_info_windl2type_1st(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_windl2type_1st = WindFunc2("b_info_windl2type_1st", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

' 2025/07/21
'单季度.管理费用/营业总收入(不含研发费用) ,s_qfa_adminexpensetogr2
Function s_qfa_adminexpensetogr2(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_qfa_adminexpensetogr2 = WindFunc2("s_qfa_adminexpensetogr2", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'是否实时逐笔全额结算(RTGS) ,f_info_etfrtgs
Function f_info_etfrtgs(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_etfrtgs = WindFunc2("f_info_etfrtgs", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'单季度.净利润(同比增长率)_GSD ,hks_qfa_yoynpt
Function hks_qfa_yoynpt(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_qfa_yoynpt = WindFunc2("hks_qfa_yoynpt", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'是否可加速到期 ,b_info_acceleratedornot
Function b_info_acceleratedornot(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_acceleratedornot = WindFunc2("b_info_acceleratedornot", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'资产减值损失 ,f_stm_is_reits_assetimpair
Function f_stm_is_reits_assetimpair(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_stm_is_reits_assetimpair = WindFunc2("f_stm_is_reits_assetimpair", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'是否含优先收购权 ,b_info_infisoffer
Function b_info_infisoffer(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_infisoffer = WindFunc2("b_info_infisoffer", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'是否含利息递延权 ,b_info_indefintepay
Function b_info_indefintepay(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_indefintepay = WindFunc2("b_info_indefintepay", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'是否含提前购回权 ,b_info_inearlredemp
Function b_info_inearlredemp(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_inearlredemp = WindFunc2("b_info_inearlredemp", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'是否含有条件赎回条款 ,b_info_incondicall
Function b_info_incondicall(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_incondicall = WindFunc2("b_info_incondicall", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'是否含现金要约条款 ,b_info_incashrepur
Function b_info_incashrepur(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_incashrepur = WindFunc2("b_info_incashrepur", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'是否含调整票面利率条款 ,b_info_incouprate
Function b_info_incouprate(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_incouprate = WindFunc2("b_info_incouprate", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'是否含赎回条款 ,b_info_indcaloption
Function b_info_indcaloption(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_indcaloption = WindFunc2("b_info_indcaloption", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'是否含转股条款 ,b_info_inequitconve
Function b_info_inequitconve(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_inequitconve = WindFunc2("b_info_inequitconve", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'是否含回售条款 ,b_info_inputoption
Function b_info_inputoption(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_inputoption = WindFunc2("b_info_inputoption", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'是否含定向转让条款 ,b_info_inprivapla
Function b_info_inprivapla(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_inprivapla = WindFunc2("b_info_inprivapla", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'是否含开放退出登记 ,b_info_inooutstadex
Function b_info_inooutstadex(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_inooutstadex = WindFunc2("b_info_inooutstadex", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'期权隐含波动率(交易所) ,w_anal_impliedvol_exch
Function w_anal_impliedvol_exch(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_anal_impliedvol_exch = WindFunc2("w_anal_impliedvol_exch", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'期权期限类型 ,w_op_termtype
Function w_op_termtype(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_op_termtype = WindFunc2("w_op_termtype", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), optionalParams)
End Function

'期权规模类型 ,w_op_multipliertype
Function w_op_multipliertype(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_op_multipliertype = WindFunc2("w_op_multipliertype", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), optionalParams)
End Function

' 2025/07/23
'基金经办会计师 ,f_info_auditor
Function f_info_auditor(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_auditor = WindFunc2("f_info_auditor", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'基金经办律师 ,f_info_attorney
Function f_info_attorney(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_attorney = WindFunc2("f_info_attorney", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'基金运作综合费率(年化) ,f_info_terfops
Function f_info_terfops(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_terfops = WindFunc2("f_info_terfops", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'2025/7/24
'主体评级(YY) ,b_inst_yyissuerrating_1
Function b_inst_yyissuerrating_1(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_inst_yyissuerrating_1 = WindFunc2("b_inst_yyissuerrating_1", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'2025/7/28
'扣除非经常性损益后归属母公司股东的净利润 ,s_fa_deductedprofit_1
Function s_fa_deductedprofit_1(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_fa_deductedprofit_1 = WindFunc2("s_fa_deductedprofit_1", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'ISIN提取Wind代码(可选交易所) ,isin_windcode_1
Function isin_windcode_1(ISINCODE_ As String, ExchangeType_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    isin_windcode_1 = WindFunc2("isin_windcode_1", 2, 1, ISINCODE_, ExchangeType_, optionalParams)
End Function

'首发募集资金监管银行名称 ,s_ipo_collection_bank
Function s_ipo_collection_bank(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_ipo_collection_bank = WindFunc2("s_ipo_collection_bank", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), optionalParams)
End Function

'首发募集资金监管银行账户 ,s_ipo_collection_acct
Function s_ipo_collection_acct(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_ipo_collection_acct = WindFunc2("s_ipo_collection_acct", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), optionalParams)
End Function

'增发募集资金监管银行名称 ,s_fellow_collection_bank
Function s_fellow_collection_bank(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_fellow_collection_bank = WindFunc2("s_fellow_collection_bank", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), Year_, optionalParams)
End Function

'增发募集资金监管银行账户 ,s_fellow_collection_acct
Function s_fellow_collection_acct(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_fellow_collection_acct = WindFunc2("s_fellow_collection_acct", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), Year_, optionalParams)
End Function

'项目资产所在省份 ,f_info_reitsassetprov
Function f_info_reitsassetprov(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_reitsassetprov = WindFunc2("f_info_reitsassetprov", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

' 2025/07/30
'可能被实施退市风险警示 ,s_info_riskwarningpre
Function s_info_riskwarningpre(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_info_riskwarningpre = WindFunc2("s_info_riskwarningpre", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'基金规模合计 ,f_netasset_total2
Function f_netasset_total2(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_netasset_total2 = WindFunc2("f_netasset_total2", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

' 2025/07/31
'主做市商 ,f_info_primyMrkr
Function f_info_primyMrkr(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_primyMrkr = WindFunc2("f_info_primymrkr", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'一般做市商 ,f_info_grlMrkr
Function f_info_grlMrkr(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_grlMrkr = WindFunc2("f_info_grlmrkr", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'月成交额(含大宗交易) ,s_mq_amount_btin
Function s_mq_amount_btin(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_mq_amount_btin = WindFunc2("s_mq_amount_btin", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), optionalParams)
End Function

' 2025/08/01
'租赁资产不良率 ,s_stmnote_npls
Function s_stmnote_npls(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_npls = WindFunc2("s_stmnote_npls", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), Year_, optionalParams)
End Function

' 2025/08/05
'跟踪标的基金数量 ,i_info_trackedbyfundsnum
Function i_info_trackedbyfundsnum(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    i_info_trackedbyfundsnum = WindFunc2("i_info_trackedbyfundsnum", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "I"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'期货合约展期年化收益率 ,fut_anyield_roll
Function fut_anyield_roll(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_anyield_roll = WindFunc2("fut_anyield_roll", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'第一通知日 ,fut_info_fndate
Function fut_info_fndate(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_info_fndate = WindFunc2("fut_info_fndate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'首发发行人律师 ,hks_ipo_legaladvisor_cmpy
Function hks_ipo_legaladvisor_cmpy(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_ipo_legaladvisor_cmpy = WindFunc2("hks_ipo_legaladvisor_cmpy", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), optionalParams)
End Function

'股份支付(销售费用) ,s_stmnote_others_7649
Function s_stmnote_others_7649(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_others_7649 = WindFunc2("s_stmnote_others_7649", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'股份支付(管理费用) ,s_stmnote_others_7650
Function s_stmnote_others_7650(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_others_7650 = WindFunc2("s_stmnote_others_7650", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'研发费用-股份支付 ,s_stmnote_others_7651
Function s_stmnote_others_7651(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_others_7651 = WindFunc2("s_stmnote_others_7651", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'2025/08/06
'境外业务收入占比 ,s_stmnote_seg_1501_pct
Function s_stmnote_seg_1501_pct(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_seg_1501_pct = WindFunc2("s_stmnote_seg_1501_pct", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'2025/08/07
'贷款逾期率 ,s_stmnote_bank_ldr
Function s_stmnote_bank_ldr(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_bank_ldr = WindFunc2("s_stmnote_bank_ldr", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'2025/08/13
'前十大重仓股行业名称(申万2021) ,f_prt_top10name_sw2021
Function f_prt_top10name_sw2021(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_top10name_sw2021 = WindFunc2("f_prt_top10name_sw2021", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), TopN, optionalParams)
End Function

'前十大重仓股行业占基金净值比(申万2021) ,f_prt_top10ratio_sw2021
Function f_prt_top10ratio_sw2021(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_top10ratio_sw2021 = WindFunc2("f_prt_top10ratio_sw2021", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), TopN, optionalParams)
End Function

'纳入港股通日期 ,s_hksc_date
Function s_hksc_date(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_hksc_date = WindFunc2("s_hksc_date", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'研发费用-差旅费 ,s_stmnote_rdtravel
Function s_stmnote_rdtravel(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_rdtravel = WindFunc2("s_stmnote_rdtravel", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'担保人中文简称 ,b_agency_guarantor_abbr
Function b_agency_guarantor_abbr(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_agency_guarantor_abbr = WindFunc2("b_agency_guarantor_abbr", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

' 2025/08/15
'固定资产-房屋及建筑物-原值 ,s_stmnote_fahb
Function s_stmnote_fahb(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_fahb = WindFunc2("s_stmnote_fahb", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'固定资产-机器设备-原值 ,s_stmnote_fame
Function s_stmnote_fame(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_fame = WindFunc2("s_stmnote_fame", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'固定资产-运输工具-原值 ,s_stmnote_fate
Function s_stmnote_fate(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_fate = WindFunc2("s_stmnote_fate", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'固定资产-其他-原值 ,s_stmnote_fao
Function s_stmnote_fao(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_fao = WindFunc2("s_stmnote_fao", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'截止指定日期最新业绩快报报告期 ,s_performanceexpress_lrsd
Function s_performanceexpress_lrsd(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_performanceexpress_lrsd = WindFunc2("s_performanceexpress_lrsd", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'所属中资股类型 ,s_info_cstype
Function s_info_cstype(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_info_cstype = WindFunc2("s_info_cstype", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), optionalParams)
End Function

' 2025/08/26
'期货套保多头保证金(支持历史) ,fut_info_hedgelong_margin
Function fut_info_hedgelong_margin(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_info_hedgelong_margin = WindFunc2("fut_info_hedgelong_margin", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'期货套保空头保证金(支持历史) ,fut_info_hedgeshort_margin
Function fut_info_hedgeshort_margin(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_info_hedgeshort_margin = WindFunc2("fut_info_hedgeshort_margin", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'证券扩位简称 ,s_info_eaname
Function s_info_eaname(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_info_eaname = WindFunc2("s_info_eaname", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), optionalParams)
End Function

'利息收入 ,s_stmnote_nii_1
Function s_stmnote_nii_1(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_nii_1 = WindFunc2("s_stmnote_nii_1", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'买入返售金融资产利息收入 ,s_stmnote_nii_2
Function s_stmnote_nii_2(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_nii_2 = WindFunc2("s_stmnote_nii_2", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'买入返售金融资产利息收入-约定购回利息收入 ,s_stmnote_nii_3
Function s_stmnote_nii_3(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_nii_3 = WindFunc2("s_stmnote_nii_3", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'买入返售金融资产利息收入-股权质押回购利息收入 ,s_stmnote_nii_4
Function s_stmnote_nii_4(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_nii_4 = WindFunc2("s_stmnote_nii_4", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'买入返售金融资产利息收入-股票质押回购利息收入 ,s_stmnote_nii_5
Function s_stmnote_nii_5(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_nii_5 = WindFunc2("s_stmnote_nii_5", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'拆出资金利息收入 ,s_stmnote_nii_6
Function s_stmnote_nii_6(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_nii_6 = WindFunc2("s_stmnote_nii_6", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'存放及拆放同业利息收入 ,s_stmnote_nii_7
Function s_stmnote_nii_7(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_nii_7 = WindFunc2("s_stmnote_nii_7", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'存放中央银行利息收入 ,s_stmnote_nii_8
Function s_stmnote_nii_8(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_nii_8 = WindFunc2("s_stmnote_nii_8", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'存款利息收入 ,s_stmnote_nii_9
Function s_stmnote_nii_9(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_nii_9 = WindFunc2("s_stmnote_nii_9", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'发放贷款和垫款利息收入 ,s_stmnote_nii_10
Function s_stmnote_nii_10(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_nii_10 = WindFunc2("s_stmnote_nii_10", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'货币资金及结算备付金利息收入 ,s_stmnote_nii_11
Function s_stmnote_nii_11(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_nii_11 = WindFunc2("s_stmnote_nii_11", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'金融投资利息收入 ,s_stmnote_nii_12
Function s_stmnote_nii_12(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_nii_12 = WindFunc2("s_stmnote_nii_12", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'其他按实际利率法计算的金融资产产生的利息收入 ,s_stmnote_nii_13
Function s_stmnote_nii_13(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_nii_13 = WindFunc2("s_stmnote_nii_13", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'融出资金利息收入 ,s_stmnote_nii_14
Function s_stmnote_nii_14(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_nii_14 = WindFunc2("s_stmnote_nii_14", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'融资融券利息收入 ,s_stmnote_nii_15
Function s_stmnote_nii_15(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_nii_15 = WindFunc2("s_stmnote_nii_15", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'应收融资租赁款利息收入 ,s_stmnote_nii_16
Function s_stmnote_nii_16(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_nii_16 = WindFunc2("s_stmnote_nii_16", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'债券投资利息收入 ,s_stmnote_nii_17
Function s_stmnote_nii_17(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_nii_17 = WindFunc2("s_stmnote_nii_17", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'地方政府债市值增长率 ,f_prt_munibondgrowth
Function f_prt_munibondgrowth(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_munibondgrowth = WindFunc2("f_prt_munibondgrowth", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'地方政府债市值占基金资产净值比例增长 ,f_prt_munibondtonavgrowth
Function f_prt_munibondtonavgrowth(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_munibondtonavgrowth = WindFunc2("f_prt_munibondtonavgrowth", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'债权投资利息收入 ,s_stmnote_nii_18
Function s_stmnote_nii_18(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_nii_18 = WindFunc2("s_stmnote_nii_18", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'其他债权投资利息收入 ,s_stmnote_nii_19
Function s_stmnote_nii_19(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_nii_19 = WindFunc2("s_stmnote_nii_19", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'其他利息收入 ,s_stmnote_nii_20
Function s_stmnote_nii_20(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_nii_20 = WindFunc2("s_stmnote_nii_20", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'应收账款周转率(TTM) ,s_fa_arturn_ttm
Function s_fa_arturn_ttm(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_fa_arturn_ttm = WindFunc2("s_fa_arturn_ttm", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'流动资产周转率(TTM) ,s_fa_caturn_ttm
Function s_fa_caturn_ttm(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_fa_caturn_ttm = WindFunc2("s_fa_caturn_ttm", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'大股东类型 ,s_holder_type
Function s_holder_type(WINDCODE_ As Variant, DEALDATE_ As Variant, TopN_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_holder_type = WindFunc2("s_holder_type", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(DEALDATE_), TopN_, optionalParams)
End Function

'应收账款-主要欠款人欠款金额合计 ,s_stmnote_ar_debtor_sum
Function s_stmnote_ar_debtor_sum(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_ar_debtor_sum = WindFunc2("s_stmnote_ar_debtor_sum", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'发行人次高信用评级 ,b_info_sechighrating
Function b_info_sechighrating(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_sechighrating = WindFunc2("b_info_sechighrating", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_), optionalParams)
End Function

'债券次高信用评级 ,b_info_sechighbondrate
Function b_info_sechighbondrate(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_sechighbondrate = WindFunc2("b_info_sechighbondrate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_), optionalParams)
End Function

'代理买卖证券款利息支出 ,s_stmnote_nii_21
Function s_stmnote_nii_21(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_nii_21 = WindFunc2("s_stmnote_nii_21", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'租赁负债利息支出 ,s_stmnote_nii_22
Function s_stmnote_nii_22(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_nii_22 = WindFunc2("s_stmnote_nii_22", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'销售地区 ,f_info_distributionarea
Function f_info_distributionarea(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_distributionarea = WindFunc2("f_info_distributionarea", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'认购比例确认公告日 ,f_issue_oef_confirmdate
Function f_issue_oef_confirmdate(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_issue_oef_confirmdate = WindFunc2("f_issue_oef_confirmdate", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'CIK代码 ,hks_info_cik
Function hks_info_cik(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_info_cik = WindFunc2("hks_info_cik", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), optionalParams)
End Function

'融资(含融券)的金额/净资本 ,s_stmnote_sec_10
Function s_stmnote_sec_10(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_sec_10 = WindFunc2("s_stmnote_sec_10", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'其他资产减值损失 ,s_stm07_cs_132
Function s_stm07_cs_132(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stm07_cs_132 = WindFunc2("s_stm07_cs_132", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'收盘价修正久期(行/到) ,b_anal_modifiedduration2
Function b_anal_modifiedduration2(WINDCODE_ As Variant, DEALDATE_ As Variant, TYPE_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_anal_modifiedduration2 = WindFunc2("b_anal_modifiedduration2", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_), TYPE_, optionalParams)
End Function

'收盘价久期(行/到) ,b_anal_duration2
Function b_anal_duration2(WINDCODE_ As Variant, DEALDATE_ As Variant, TYPE_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_anal_duration2 = WindFunc2("b_anal_duration2", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_), TYPE_, optionalParams)
End Function

'首发基础承销费率 ,hks_ipo_usfeerate_fix
Function hks_ipo_usfeerate_fix(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_ipo_usfeerate_fix = WindFunc2("hks_ipo_usfeerate_fix", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), optionalParams)
End Function

'首发浮动承销费率 ,hks_ipo_usfeerate_float
Function hks_ipo_usfeerate_float(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_ipo_usfeerate_float = WindFunc2("hks_ipo_usfeerate_float", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), optionalParams)
End Function

'上市后首次分红年份 ,s_div_firstyear
Function s_div_firstyear(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_div_firstyear = WindFunc2("s_div_firstyear", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), optionalParams)
End Function

'品种隐含波动率曲面(按Delta) ,w_info_d_vol_surface
Function w_info_d_vol_surface(WINDCODE_ As Variant, TRADEDATE_ As Variant, Delta As String, Term_ As String, Construction As String, Exercisetype As String, Multipliertype As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_info_d_vol_surface = WindFunc2("w_info_d_vol_surface", 7, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), Delta, Term_, Construction, Exercisetype, Multipliertype, optionalParams)
End Function

'主承销商自营资金获配金额 ,b_info_amtpropfdleundwt
Function b_info_amtpropfdleundwt(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_amtpropfdleundwt = WindFunc2("b_info_amtpropfdleundwt", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'主承销商自营资金获配说明 ,b_info_exppropfdleundwt
Function b_info_exppropfdleundwt(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_exppropfdleundwt = WindFunc2("b_info_exppropfdleundwt", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'区间收益率(自然日年化) ,i_risk_returnyearly_naturalday
Function i_risk_returnyearly_naturalday(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    i_risk_returnyearly_naturalday = WindFunc2("i_risk_returnyearly_naturalday", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "I"), GetValidDate(StartDate_), GetValidDate(EndDate_), optionalParams)
End Function

'2025/09/01
'首发预计募集资金净额 ,s_ipo_expectednetcollection
Function s_ipo_expectednetcollection(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_ipo_expectednetcollection = WindFunc2("s_ipo_expectednetcollection", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), optionalParams)
End Function

'区间优先股募集资金合计 ,s_prfshareissue_collection
Function s_prfshareissue_collection(WINDCODE_ As Variant, StartDate_ As Variant, DATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_prfshareissue_collection = WindFunc2("s_prfshareissue_collection", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(StartDate_), GetValidDate(DATE_), optionalParams)
End Function

'是否科技创新债券 ,b_info_isscitechbond
Function b_info_isscitechbond(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_isscitechbond = WindFunc2("b_info_isscitechbond", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function


' 2025/09/16
'首发市盈率(超额配售前) ,s_ipo_pebeforeoverallot
Function s_ipo_pebeforeoverallot(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_ipo_pebeforeoverallot = WindFunc2("s_ipo_pebeforeoverallot", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), optionalParams)
End Function

'交割成本(估) ,b_tbf_vdeliverycost
Function b_tbf_vdeliverycost(WINDCODE_ As Variant, DeliveryCode_ As String, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_tbf_vdeliverycost = WindFunc2("b_tbf_vdeliverycost", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), DeliveryCode_, GetValidDate(TRADEDATE_), optionalParams)
End Function

'基差(估) ,b_tbf_vbasis01
Function b_tbf_vbasis01(WINDCODE_ As Variant, PriceType_ As String, DeliveryCode_ As String, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_tbf_vbasis01 = WindFunc2("b_tbf_vbasis01", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), PriceType_, DeliveryCode_, GetValidDate(TRADEDATE_), optionalParams)
End Function

'净基差(估) ,b_tbf_vnetbasis01
Function b_tbf_vnetbasis01(WINDCODE_ As Variant, PriceType_ As String, DeliveryCode_ As String, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_tbf_vnetbasis01 = WindFunc2("b_tbf_vnetbasis01", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), PriceType_, DeliveryCode_, GetValidDate(TRADEDATE_), optionalParams)
End Function

'IRR(估) ,b_tbf_virr01
Function b_tbf_virr01(WINDCODE_ As Variant, PriceType_ As String, DeliveryCode_ As String, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_tbf_virr01 = WindFunc2("b_tbf_virr01", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), PriceType_, DeliveryCode_, GetValidDate(TRADEDATE_), optionalParams)
End Function

'隐含利率(估) ,b_tbf_vfytm01
Function b_tbf_vfytm01(WINDCODE_ As Variant, PriceType_ As String, DeliveryCode_ As String, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_tbf_vfytm01 = WindFunc2("b_tbf_vfytm01", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), PriceType_, DeliveryCode_, GetValidDate(TRADEDATE_), optionalParams)
End Function

'期现价差(估) ,b_tbf_vspread01
Function b_tbf_vspread01(WINDCODE_ As Variant, PriceType_ As String, DeliveryCode_ As String, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_tbf_vspread01 = WindFunc2("b_tbf_vspread01", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), PriceType_, DeliveryCode_, GetValidDate(TRADEDATE_), optionalParams)
End Function

'CTD(估) ,b_tbf_vctd02
Function b_tbf_vctd02(WINDCODE_ As Variant, PriceType_ As String, TradingVenue_ As String, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_tbf_vctd02 = WindFunc2("b_tbf_vctd02", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), PriceType_, TradingVenue_, GetValidDate(TRADEDATE_), optionalParams)
End Function

'基差(CTD估) ,b_tbf_vbasis02
Function b_tbf_vbasis02(WINDCODE_ As Variant, PriceType_ As String, TradingVenue_ As String, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_tbf_vbasis02 = WindFunc2("b_tbf_vbasis02", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), PriceType_, TradingVenue_, GetValidDate(TRADEDATE_), optionalParams)
End Function

'净基差(CTD估) ,b_tbf_vnetbasis02
Function b_tbf_vnetbasis02(WINDCODE_ As Variant, PriceType_ As String, TradingVenue_ As String, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_tbf_vnetbasis02 = WindFunc2("b_tbf_vnetbasis02", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), PriceType_, TradingVenue_, GetValidDate(TRADEDATE_), optionalParams)
End Function

'IRR(CTD估) ,b_tbf_virr02
Function b_tbf_virr02(WINDCODE_ As Variant, PriceType_ As String, TradingVenue_ As String, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_tbf_virr02 = WindFunc2("b_tbf_virr02", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), PriceType_, TradingVenue_, GetValidDate(TRADEDATE_), optionalParams)
End Function

'隐含利率(CTD估) ,b_tbf_vfytm02
Function b_tbf_vfytm02(WINDCODE_ As Variant, PriceType_ As String, TradingVenue_ As String, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_tbf_vfytm02 = WindFunc2("b_tbf_vfytm02", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), PriceType_, TradingVenue_, GetValidDate(TRADEDATE_), optionalParams)
End Function

'期现价差(CTD估) ,b_tbf_vspread02
Function b_tbf_vspread02(WINDCODE_ As Variant, PriceType_ As String, TradingVenue_ As String, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_tbf_vspread02 = WindFunc2("b_tbf_vspread02", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), PriceType_, TradingVenue_, GetValidDate(TRADEDATE_), optionalParams)
End Function

'区间涨跌幅(年化) ,f_pq_pctchange_a
Function f_pq_pctchange_a(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_pq_pctchange_a = WindFunc2("f_pq_pctchange_a", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(StartDate_), GetValidDate(EndDate_), optionalParams)
End Function

'基金规模(币种转换) ,f_info_fundscale_cc
Function f_info_fundscale_cc(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_fundscale_cc = WindFunc2("f_info_fundscale_cc", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'发行条款 ,b_issue_terms
Function b_issue_terms(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_issue_terms = WindFunc2("b_issue_terms", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'转售开始日 ,b_info_restartdate
Function b_info_restartdate(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_restartdate = WindFunc2("b_info_restartdate", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'转售截止日 ,b_info_reenddate
Function b_info_reenddate(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_reenddate = WindFunc2("b_info_reenddate", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'最新公布拟转售金额 ,b_info_latannproreamt
Function b_info_latannproreamt(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_latannproreamt = WindFunc2("b_info_latannproreamt", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'最新实施转售金额 ,b_info_latimpreamt
Function b_info_latimpreamt(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_latimpreamt = WindFunc2("b_info_latimpreamt", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'品种波动率曲面分位数 ,w_info_m_vol_sufpctl
Function w_info_m_vol_sufpctl(WINDCODE_ As Variant, TRADEDATE_ As Variant, Moneyness_ As String, Term_ As String, Method_ As String, Exercisetype_ As String, Multipliertype_ As String, StartDate_ As Variant, DATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_info_m_vol_sufpctl = WindFunc2("w_info_m_vol_sufpctl", 9, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), Moneyness_, Term_, Method_, Exercisetype_, Multipliertype_, GetValidDate(StartDate_), GetValidDate(DATE_), optionalParams)
End Function

'期权波动率涨跌 ,w_anal_undimpvolchg
Function w_anal_undimpvolchg(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_anal_undimpvolchg = WindFunc2("w_anal_undimpvolchg", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'平值期权代码(价值状态) ,w_info_m_atmcode
Function w_info_m_atmcode(WINDCODE_ As Variant, TRADEDATE_ As Variant, ExpirationDate_ As Variant, OptionType_ As String, Moneyness_ As Double, AdjustmentState_ As String, Exercisetype_ As String, TermType_ As String, Multipliertype_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_info_m_atmcode = WindFunc2("w_info_m_atmcode", 9, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), GetValidDate(ExpirationDate_), OptionType_, Moneyness_, AdjustmentState_, Exercisetype_, TermType_, Multipliertype_, optionalParams)
End Function

'Wind ESG投资基金类型 ,s_fund_esg_tax_wind
Function s_fund_esg_tax_wind(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_fund_esg_tax_wind = WindFunc2("s_fund_esg_tax_wind", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), optionalParams)
End Function

'是否全额可赎回 ,b_info_makewholecall
Function b_info_makewholecall(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_makewholecall = WindFunc2("b_info_makewholecall", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

' 2025/09/25
'是否科技金融领域基金 ,f_chapter5_finance_tech
Function f_chapter5_finance_tech(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_chapter5_finance_tech = WindFunc2("f_chapter5_finance_tech", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'是否绿色金融领域基金 ,f_chapter5_finance_green
Function f_chapter5_finance_green(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_chapter5_finance_green = WindFunc2("f_chapter5_finance_green", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'是否ESG主题基金 ,f_chapter5_products_ESG
Function f_chapter5_products_ESG(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_chapter5_products_ESG = WindFunc2("f_chapter5_products_esg", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'是否普惠金融领域基金 ,f_chapter5_finance_inclusive
Function f_chapter5_finance_inclusive(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_chapter5_finance_inclusive = WindFunc2("f_chapter5_finance_inclusive", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'是否中小微企业主题基金 ,f_chapter5_products_sme
Function f_chapter5_products_sme(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_chapter5_products_sme = WindFunc2("f_chapter5_products_sme", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'是否民营企业主题基金 ,f_chapter5_products_enterprise
Function f_chapter5_products_enterprise(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_chapter5_products_enterprise = WindFunc2("f_chapter5_products_enterprise", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'是否三农领域主题基金 ,f_chapter5_products_agriculture
Function f_chapter5_products_agriculture(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_chapter5_products_agriculture = WindFunc2("f_chapter5_products_agriculture", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'是否民生消费主题基金 ,f_chapter5_products_consumer
Function f_chapter5_products_consumer(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_chapter5_products_consumer = WindFunc2("f_chapter5_products_consumer", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'是否养老金融领域基金 ,f_chapter5_finance_pension
Function f_chapter5_finance_pension(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_chapter5_finance_pension = WindFunc2("f_chapter5_finance_pension", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'是否数字金融领域基金 ,f_chapter5_finance_digital
Function f_chapter5_finance_digital(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_chapter5_finance_digital = WindFunc2("f_chapter5_finance_digital", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'是否数字产业化主题基金 ,f_chapter5_digital_industries
Function f_chapter5_digital_industries(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_chapter5_digital_industries = WindFunc2("f_chapter5_digital_industries", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'是否产业数字化主题基金 ,f_chapter5_industries_digital
Function f_chapter5_industries_digital(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_chapter5_industries_digital = WindFunc2("f_chapter5_industries_digital", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

' 2025/09/25
'区间最高价日 ,b_pq_high_date
Function b_pq_high_date(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, PriceType_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_pq_high_date = WindFunc2("b_pq_high_date", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(StartDate_), GetValidDate(EndDate_), PriceType_, optionalParams)
End Function

'区间最低价日 ,b_pq_low_date
Function b_pq_low_date(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, PriceType_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_pq_low_date = WindFunc2("b_pq_low_date", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(StartDate_), GetValidDate(EndDate_), PriceType_, optionalParams)
End Function

'IPO现场检查公告日期 ,s_ipo_onsite
Function s_ipo_onsite(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_ipo_onsite = WindFunc2("s_ipo_onsite", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), optionalParams)
End Function

'2025/10/13
'所属概念板块 ,fut_info_concept
Function fut_info_concept(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_info_concept = WindFunc2("fut_info_concept", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'月合约代码(交易所) ,fut_info_excode
Function fut_info_excode(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_info_excode = WindFunc2("fut_info_excode", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'区间最高结算价日(支持复权) ,fut_pq_highsettle_date
Function fut_pq_highsettle_date(WINDCODE_ As Variant, StartDate_ As Variant, DATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_pq_highsettle_date = WindFunc2("fut_pq_highsettle_date", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(StartDate_), GetValidDate(DATE_), optionalParams)
End Function

'区间最低结算价日(支持复权) ,fut_pq_lowsettle_date
Function fut_pq_lowsettle_date(WINDCODE_ As Variant, StartDate_ As Variant, DATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_pq_lowsettle_date = WindFunc2("fut_pq_lowsettle_date", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(StartDate_), GetValidDate(DATE_), optionalParams)
End Function

'2025/10/21
'区间再融资募集资金合计 ,hks_fellow_collection_t
Function hks_fellow_collection_t(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_fellow_collection_t = WindFunc2("hks_fellow_collection_t", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(StartDate_), GetValidDate(EndDate_), optionalParams)
End Function

'是否COCO债 ,b_capital_Ccontinent_security
Function b_capital_Ccontinent_security(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_capital_Ccontinent_security = WindFunc2("b_capital_ccontinent_security", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'期权无风险利率 ,w_info_opriskfreerate
Function w_info_opriskfreerate(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_info_opriskfreerate = WindFunc2("w_info_opriskfreerate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'期货公司会员期权持仓限额 ,w_info_oplimitfutu
Function w_info_oplimitfutu(WINDCODE_ As Variant, TRADEDATE_ As Variant, Category_ As String, Limit_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_info_oplimitfutu = WindFunc2("w_info_oplimitfutu", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), Category_, Limit_, optionalParams)
End Function

'非期货公司会员期权持仓限额 ,w_info_oplimitnonfu
Function w_info_oplimitnonfu(WINDCODE_ As Variant, TRADEDATE_ As Variant, Category_ As String, Limit_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_info_oplimitnonfu = WindFunc2("w_info_oplimitnonfu", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), Category_, Limit_, optionalParams)
End Function

'客户期权持仓限额 ,w_info_oplimitcust
Function w_info_oplimitcust(WINDCODE_ As Variant, TRADEDATE_ As Variant, Category_ As String, Limit_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_info_oplimitcust = WindFunc2("w_info_oplimitcust", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), Category_, Limit_, optionalParams)
End Function

'做市商期权持仓限额 ,w_info_oplimitmark
Function w_info_oplimitmark(WINDCODE_ As Variant, TRADEDATE_ As Variant, Category_ As String, Limit_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_info_oplimitmark = WindFunc2("w_info_oplimitmark", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), Category_, Limit_, optionalParams)
End Function

' 2025/11/06
'是否免收增值税 ,b_info_exemptvat
Function b_info_exemptvat(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_exemptvat = WindFunc2("b_info_exemptvat", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'提前兑付净价 ,b_redemption_price
Function b_redemption_price(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_redemption_price = WindFunc2("b_redemption_price", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_), optionalParams)
End Function

'提前兑付净价类型 ,b_redemption_price_type
Function b_redemption_price_type(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_redemption_price_type = WindFunc2("b_redemption_price_type", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_), optionalParams)
End Function

'增发债计划发行额 ,b_info_ado_amountplan
Function b_info_ado_amountplan(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_amountplan = WindFunc2("b_info_ado_amountplan", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债发行金额上限 ,b_info_ado_issuanceamtmax
Function b_info_ado_issuanceamtmax(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_issuanceamtmax = WindFunc2("b_info_ado_issuanceamtmax", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债公告日 ,b_info_ado_anndate
Function b_info_ado_anndate(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_anndate = WindFunc2("b_info_ado_anndate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债发行起始日 ,b_info_ado_issuestart
Function b_info_ado_issuestart(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_issuestart = WindFunc2("b_info_ado_issuestart", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债发行截止日 ,b_info_ado_issueend
Function b_info_ado_issueend(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_issueend = WindFunc2("b_info_ado_issueend", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债上市日 ,b_info_ado_listdate
Function b_info_ado_listdate(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_listdate = WindFunc2("b_info_ado_listdate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债缴款起始日 ,b_info_ado_paystart
Function b_info_ado_paystart(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_paystart = WindFunc2("b_info_ado_paystart", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债缴款截止日 ,b_info_ado_payend
Function b_info_ado_payend(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_payend = WindFunc2("b_info_ado_payend", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债分销起始日 ,b_info_ado_diststart
Function b_info_ado_diststart(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_diststart = WindFunc2("b_info_ado_diststart", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债分销截止日 ,b_info_ado_distend
Function b_info_ado_distend(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_distend = WindFunc2("b_info_ado_distend", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债手续费 ,b_info_ado_fee
Function b_info_ado_fee(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_fee = WindFunc2("b_info_ado_fee", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债招标标的 ,b_info_ado_tendertarget
Function b_info_ado_tendertarget(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_tendertarget = WindFunc2("b_info_ado_tendertarget", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债招标方式 ,b_info_ado_tendermethod
Function b_info_ado_tendermethod(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_tendermethod = WindFunc2("b_info_ado_tendermethod", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债承销方式 ,b_info_ado_underwritingmethod
Function b_info_ado_underwritingmethod(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_underwritingmethod = WindFunc2("b_info_ado_underwritingmethod", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债债券过户日 ,b_info_ado_transferdate
Function b_info_ado_transferdate(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_transferdate = WindFunc2("b_info_ado_transferdate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债投标下限 ,b_info_ado_bidmin
Function b_info_ado_bidmin(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_bidmin = WindFunc2("b_info_ado_bidmin", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债投标上限 ,b_info_ado_bidmax
Function b_info_ado_bidmax(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_bidmax = WindFunc2("b_info_ado_bidmax", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债最小投标单位 ,b_info_ado_minbidunit
Function b_info_ado_minbidunit(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_minbidunit = WindFunc2("b_info_ado_minbidunit", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债标位最低投标量 ,b_info_ado_minbidqty
Function b_info_ado_minbidqty(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_minbidqty = WindFunc2("b_info_ado_minbidqty", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债标位最高投标量 ,b_info_ado_maxbidqty
Function b_info_ado_maxbidqty(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_maxbidqty = WindFunc2("b_info_ado_maxbidqty", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债投标步长 ,b_info_ado_bidstep
Function b_info_ado_bidstep(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_bidstep = WindFunc2("b_info_ado_bidstep", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债是否要求标位连续 ,b_info_ado_continuousbidpos
Function b_info_ado_continuousbidpos(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_continuousbidpos = WindFunc2("b_info_ado_continuousbidpos", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债招标场所 ,b_info_ado_tendervenue
Function b_info_ado_tendervenue(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_tendervenue = WindFunc2("b_info_ado_tendervenue", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债招标时间 ,b_info_ado_tendertime
Function b_info_ado_tendertime(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_tendertime = WindFunc2("b_info_ado_tendertime", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债参考收益率 ,b_info_ado_refyield
Function b_info_ado_refyield(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_refyield = WindFunc2("b_info_ado_refyield", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债中标价格 ,b_info_ado_winprice
Function b_info_ado_winprice(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_winprice = WindFunc2("b_info_ado_winprice", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债实际发行额 ,b_info_ado_actualissueamt
Function b_info_ado_actualissueamt(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_actualissueamt = WindFunc2("b_info_ado_actualissueamt", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债全场倍数 ,b_info_ado_bidcoverratio
Function b_info_ado_bidcoverratio(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_bidcoverratio = WindFunc2("b_info_ado_bidcoverratio", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债边际倍数 ,b_info_ado_marginalratio
Function b_info_ado_marginalratio(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_marginalratio = WindFunc2("b_info_ado_marginalratio", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债边际利率 ,b_info_ado_marginalrate
Function b_info_ado_marginalrate(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_marginalrate = WindFunc2("b_info_ado_marginalrate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债中标利差 ,b_info_ado_bidspread
Function b_info_ado_bidspread(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_bidspread = WindFunc2("b_info_ado_bidspread", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债投标家数 ,b_info_ado_biddernum
Function b_info_ado_biddernum(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_biddernum = WindFunc2("b_info_ado_biddernum", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债有效投标家数 ,b_info_ado_validbiddernum
Function b_info_ado_validbiddernum(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_validbiddernum = WindFunc2("b_info_ado_validbiddernum", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债最低投标价位 ,b_info_ado_minbidprice
Function b_info_ado_minbidprice(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_minbidprice = WindFunc2("b_info_ado_minbidprice", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债最高投标价位 ,b_info_ado_maxbidprice
Function b_info_ado_maxbidprice(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_maxbidprice = WindFunc2("b_info_ado_maxbidprice", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债投标总量 ,b_info_ado_totalbidamt
Function b_info_ado_totalbidamt(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_totalbidamt = WindFunc2("b_info_ado_totalbidamt", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'增发债有效投标总量 ,b_info_ado_totalvalidbidamt
Function b_info_ado_totalvalidbidamt(WINDCODE_ As Variant, Batch_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_ado_totalvalidbidamt = WindFunc2("b_info_ado_totalvalidbidamt", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Batch_, optionalParams)
End Function

'非流动资产合计 ,hks_cal_bs_46
Function hks_cal_bs_46(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_bs_46 = WindFunc2("hks_cal_bs_46", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'流动资产合计 ,hks_cal_bs_25
Function hks_cal_bs_25(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_bs_25 = WindFunc2("hks_cal_bs_25", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'资产总计 ,hks_cal_bs_74
Function hks_cal_bs_74(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_bs_74 = WindFunc2("hks_cal_bs_74", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'流动负债合计 ,hks_cal_bs_93
Function hks_cal_bs_93(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_bs_93 = WindFunc2("hks_cal_bs_93", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'负债合计 ,hks_cal_bs_128
Function hks_cal_bs_128(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_bs_128 = WindFunc2("hks_cal_bs_128", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'非流动负债合计 ,hks_cal_bs_1017
Function hks_cal_bs_1017(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_bs_1017 = WindFunc2("hks_cal_bs_1017", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'归属母公司股东权益 ,hks_cal_bs_140
Function hks_cal_bs_140(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_bs_140 = WindFunc2("hks_cal_bs_140", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'股东权益合计 ,hks_cal_bs_145
Function hks_cal_bs_145(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_bs_145 = WindFunc2("hks_cal_bs_145", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'少数股东权益 ,hks_cal_bs_136
Function hks_cal_bs_136(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_bs_136 = WindFunc2("hks_cal_bs_136", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'营业开支 ,hks_cal_is_92
Function hks_cal_is_92(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_is_92 = WindFunc2("hks_cal_is_92", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'销售费用 ,hks_cal_is_47
Function hks_cal_is_47(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_is_47 = WindFunc2("hks_cal_is_47", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'管理费用 ,hks_cal_is_15
Function hks_cal_is_15(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_is_15 = WindFunc2("hks_cal_is_15", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'除税后利润(净利润) ,hks_cal_is_60
Function hks_cal_is_60(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_is_60 = WindFunc2("hks_cal_is_60", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'营业成本 ,hks_cal_is_10
Function hks_cal_is_10(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_is_10 = WindFunc2("hks_cal_is_10", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'少数股东损益 ,hks_cal_is_62
Function hks_cal_is_62(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_is_62 = WindFunc2("hks_cal_is_62", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'营业总收入 ,hks_cal_is_83
Function hks_cal_is_83(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_is_83 = WindFunc2("hks_cal_is_83", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'除税前利润 ,hks_cal_is_1016
Function hks_cal_is_1016(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_is_1016 = WindFunc2("hks_cal_is_1016", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'归属母公司股东的净利润 ,hks_cal_is_61
Function hks_cal_is_61(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_is_61 = WindFunc2("hks_cal_is_61", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'营业收入 ,hks_cal_is_9
Function hks_cal_is_9(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_is_9 = WindFunc2("hks_cal_is_9", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'所得税 ,hks_cal_is_56
Function hks_cal_is_56(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_is_56 = WindFunc2("hks_cal_is_56", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'总营业支出 ,hks_cal_is_1032
Function hks_cal_is_1032(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_is_1032 = WindFunc2("hks_cal_is_1032", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'营业利润 ,hks_cal_is_1041
Function hks_cal_is_1041(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_is_1041 = WindFunc2("hks_cal_is_1041", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'经营活动产生的现金流量净额 ,hks_cal_cs_39
Function hks_cal_cs_39(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_cs_39 = WindFunc2("hks_cal_cs_39", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'投资活动产生的现金流量净额 ,hks_cal_cs_59
Function hks_cal_cs_59(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_cs_59 = WindFunc2("hks_cal_cs_59", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'筹资活动产生的现金流量净额 ,hks_cal_cs_77
Function hks_cal_cs_77(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_cs_77 = WindFunc2("hks_cal_cs_77", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'现金及现金等价物期初余额 ,hks_cal_cs_83
Function hks_cal_cs_83(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_cs_83 = WindFunc2("hks_cal_cs_83", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'现金及现金等价物净增加额 ,hks_cal_cs_82
Function hks_cal_cs_82(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_cs_82 = WindFunc2("hks_cal_cs_82", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'汇率变动影响 ,hks_cal_cs_78
Function hks_cal_cs_78(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_cs_78 = WindFunc2("hks_cal_cs_78", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'现金及现金等价物期末余额 ,hks_cal_cs_84
Function hks_cal_cs_84(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_cal_cs_84 = WindFunc2("hks_cal_cs_84", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function

'担保人类型 ,b_guarantor_type
Function b_guarantor_type(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_guarantor_type = WindFunc2("b_guarantor_type", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'不良资产比率 ,s_npl_trust
Function s_npl_trust(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_npl_trust = WindFunc2("s_npl_trust", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), Year_, optionalParams)
End Function

' 2025/11/10
'最大回撤(行情) ,s_risk_maxdownsidelistedfund
Function s_risk_maxdownsidelistedfund(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_risk_maxdownsidelistedfund = WindFunc2("s_risk_maxdownsidelistedfund", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(StartDate_), GetValidDate(EndDate_), optionalParams)
End Function

'交易保证金(支持历史) ,s_info_margin_new
Function s_info_margin_new(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_info_margin_new = WindFunc2("s_info_margin_new", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), optionalParams)
End Function

' 2025/11/18
'区间中位数PE(TTM) ,s_val_pettm_median1
Function s_val_pettm_median1(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_val_pettm_median1 = WindFunc2("s_val_pettm_median1", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(StartDate_), GetValidDate(EndDate_), optionalParams)
End Function

'到期日期权持仓量 ,w_info_expiryoptionoi
Function w_info_expiryoptionoi(WINDCODE_ As Variant, TRADEDATE_ As Variant, ExpirationDate_ As Variant, Exercisetype_ As String, TermType_ As String, Multipliertype_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_info_expiryoptionoi = WindFunc2("w_info_expiryoptionoi", 6, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), GetValidDate(ExpirationDate_), Exercisetype_, TermType_, Multipliertype_, optionalParams)
End Function

'到期日认购期权持仓量 ,w_info_expirycalloi
Function w_info_expirycalloi(WINDCODE_ As Variant, TRADEDATE_ As Variant, ExpirationDate_ As Variant, Exercisetype_ As String, TermType_ As String, Multipliertype_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_info_expirycalloi = WindFunc2("w_info_expirycalloi", 6, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), GetValidDate(ExpirationDate_), Exercisetype_, TermType_, Multipliertype_, optionalParams)
End Function

'到期日认沽期权持仓量 ,w_info_expiryputoi
Function w_info_expiryputoi(WINDCODE_ As Variant, TRADEDATE_ As Variant, ExpirationDate_ As Variant, Exercisetype_ As String, TermType_ As String, Multipliertype_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_info_expiryputoi = WindFunc2("w_info_expiryputoi", 6, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), GetValidDate(ExpirationDate_), Exercisetype_, TermType_, Multipliertype_, optionalParams)
End Function

'到期日期权持仓量认沽认购比率 ,w_anal_expiryoiratio
Function w_anal_expiryoiratio(WINDCODE_ As Variant, TRADEDATE_ As Variant, ExpirationDate_ As Variant, Exercisetype_ As String, TermType_ As String, Multipliertype_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_anal_expiryoiratio = WindFunc2("w_anal_expiryoiratio", 6, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), GetValidDate(ExpirationDate_), Exercisetype_, TermType_, Multipliertype_, optionalParams)
End Function

'到期日期权成交量 ,w_info_expiryoptionvolume
Function w_info_expiryoptionvolume(WINDCODE_ As Variant, TRADEDATE_ As Variant, ExpirationDate_ As Variant, Exercisetype_ As String, TermType_ As String, Multipliertype_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_info_expiryoptionvolume = WindFunc2("w_info_expiryoptionvolume", 6, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), GetValidDate(ExpirationDate_), Exercisetype_, TermType_, Multipliertype_, optionalParams)
End Function

'到期日认购期权成交量 ,w_info_expirycallvolume
Function w_info_expirycallvolume(WINDCODE_ As Variant, TRADEDATE_ As Variant, ExpirationDate_ As Variant, Exercisetype_ As String, TermType_ As String, Multipliertype_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_info_expirycallvolume = WindFunc2("w_info_expirycallvolume", 6, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), GetValidDate(ExpirationDate_), Exercisetype_, TermType_, Multipliertype_, optionalParams)
End Function

'到期日认沽期权成交量 ,w_info_expiryputvolume
Function w_info_expiryputvolume(WINDCODE_ As Variant, TRADEDATE_ As Variant, ExpirationDate_ As Variant, Exercisetype_ As String, TermType_ As String, Multipliertype_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_info_expiryputvolume = WindFunc2("w_info_expiryputvolume", 6, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), GetValidDate(ExpirationDate_), Exercisetype_, TermType_, Multipliertype_, optionalParams)
End Function

'到期日期权成交量认沽认购比率 ,w_anal_expiryvolumeratio
Function w_anal_expiryvolumeratio(WINDCODE_ As Variant, TRADEDATE_ As Variant, ExpirationDate_ As Variant, Exercisetype_ As String, TermType_ As String, Multipliertype_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_anal_expiryvolumeratio = WindFunc2("w_anal_expiryvolumeratio", 6, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), GetValidDate(ExpirationDate_), Exercisetype_, TermType_, Multipliertype_, optionalParams)
End Function

'到期日期权成交额 ,w_info_expiryoptionamount
Function w_info_expiryoptionamount(WINDCODE_ As Variant, TRADEDATE_ As Variant, ExpirationDate_ As Variant, Exercisetype_ As String, TermType_ As String, Multipliertype_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_info_expiryoptionamount = WindFunc2("w_info_expiryoptionamount", 6, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), GetValidDate(ExpirationDate_), Exercisetype_, TermType_, Multipliertype_, optionalParams)
End Function

'到期日认购期权成交额 ,w_info_expirycallamount
Function w_info_expirycallamount(WINDCODE_ As Variant, TRADEDATE_ As Variant, ExpirationDate_ As Variant, Exercisetype_ As String, TermType_ As String, Multipliertype_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_info_expirycallamount = WindFunc2("w_info_expirycallamount", 6, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), GetValidDate(ExpirationDate_), Exercisetype_, TermType_, Multipliertype_, optionalParams)
End Function

'到期日认沽期权成交额 ,w_info_expiryputamount
Function w_info_expiryputamount(WINDCODE_ As Variant, TRADEDATE_ As Variant, ExpirationDate_ As Variant, Exercisetype_ As String, TermType_ As String, Multipliertype_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_info_expiryputamount = WindFunc2("w_info_expiryputamount", 6, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), GetValidDate(ExpirationDate_), Exercisetype_, TermType_, Multipliertype_, optionalParams)
End Function

'到期日期权成交额认沽认购比率 ,w_anal_expiryamtratio
Function w_anal_expiryamtratio(WINDCODE_ As Variant, TRADEDATE_ As Variant, ExpirationDate_ As Variant, Exercisetype_ As String, TermType_ As String, Multipliertype_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    w_anal_expiryamtratio = WindFunc2("w_anal_expiryamtratio", 6, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), GetValidDate(ExpirationDate_), Exercisetype_, TermType_, Multipliertype_, optionalParams)
End Function

' 2025/11/18
'区间涨跌幅(包含上市首日涨跌幅) ,f_pq_pctchange2
Function f_pq_pctchange2(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_pq_pctchange2 = WindFunc2("f_pq_pctchange2", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(StartDate_), GetValidDate(EndDate_), optionalParams)
End Function

'公司名称提取发债企业代码 ,corporatename_enterprisecode
Function corporatename_enterprisecode(CompanyFullname_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    corporatename_enterprisecode = WindFunc2("corporatename_enterprisecode", 1, 1, CompanyFullname_, optionalParams)
End Function

' 2025/11/20
'商品期货特殊时点价 ,fut_dq_price_commodity
Function fut_dq_price_commodity(WINDCODE_ As Variant, TRADEDATE_ As Variant, Point_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_dq_price_commodity = WindFunc2("fut_dq_price_commodity", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), Point_, optionalParams)
End Function

' 2025/11/24
'短期融资券市值占基金资产总值比 ,f_prt_cptoasset
Function f_prt_cptoasset(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_cptoasset = WindFunc2("f_prt_cptoasset", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'资产总计复合年增长率 ,s_fa_cagr_ta
Function s_fa_cagr_ta(WINDCODE_ As Variant, Year_ As Integer, N_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_fa_cagr_ta = WindFunc2("s_fa_cagr_ta", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), Year_, N_, optionalParams)
End Function

'营业收入复合年增长率 ,s_fa_cagr_or
Function s_fa_cagr_or(WINDCODE_ As Variant, Year_ As Integer, N_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_fa_cagr_or = WindFunc2("s_fa_cagr_or", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), Year_, N_, optionalParams)
End Function

' 2025/11/27
'区间日均总市值(剔除停牌日) ,s_pq_avgmv_es
Function s_pq_avgmv_es(WINDCODE_ As Variant, StartDate_ As Variant, DATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_pq_avgmv_es = WindFunc2("s_pq_avgmv_es", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(StartDate_), GetValidDate(DATE_), optionalParams)
End Function

'区间日均A股市值(不含限售股)(剔除停牌日) ,s_pq_avgashrmv2_es
Function s_pq_avgashrmv2_es(WINDCODE_ As Variant, StartDate_ As Variant, DATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_pq_avgashrmv2_es = WindFunc2("s_pq_avgashrmv2_es", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(StartDate_), GetValidDate(DATE_), optionalParams)
End Function

'区间日均A股市值(含限售股)(剔除停牌日) ,s_pq_avgashrmv_es
Function s_pq_avgashrmv_es(WINDCODE_ As Variant, StartDate_ As Variant, DATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_pq_avgashrmv_es = WindFunc2("s_pq_avgashrmv_es", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(StartDate_), GetValidDate(DATE_), optionalParams)
End Function

' 2025/12/3

'正股总市值1 ,cb_dq_stockmktcap1
Function cb_dq_stockmktcap1(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    cb_dq_stockmktcap1 = WindFunc2("cb_dq_stockmktcap1", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'正股总市值2 ,cb_dq_stockmktcap2
Function cb_dq_stockmktcap2(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    cb_dq_stockmktcap2 = WindFunc2("cb_dq_stockmktcap2", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'年度累计分红总额 ,hks_div_aualaccmdiv_i
Function hks_div_aualaccmdiv_i(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_div_aualaccmdiv_i = WindFunc2("hks_div_aualaccmdiv_i", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_, optionalParams)
End Function


'2025/12/10
'管理费率变更日期 ,f_info_managementfeechangedate
Function f_info_managementfeechangedate(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_managementfeechangedate = WindFunc2("f_info_managementfeechangedate", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'托管费率变更日期 ,f_info_custodianfeechangedate
Function f_info_custodianfeechangedate(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_custodianfeechangedate = WindFunc2("f_info_custodianfeechangedate", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'销售服务费率变更日期 ,f_info_salesfeechangedate
Function f_info_salesfeechangedate(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_salesfeechangedate = WindFunc2("f_info_salesfeechangedate", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'审计费用 ,hks_stmnote_af
Function hks_stmnote_af(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_stmnote_af = WindFunc2("hks_stmnote_af", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'审计相关费用 ,hks_stmnote_arf
Function hks_stmnote_arf(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_stmnote_arf = WindFunc2("hks_stmnote_arf", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'其他应收款-主要欠款人名称 ,s_stmnote_or_debtorname
Function s_stmnote_or_debtorname(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_or_debtorname = WindFunc2("s_stmnote_or_debtorname", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TopN_, optionalParams)
End Function

'其他应收款-主要欠款人欠款金额 ,s_stmnote_or_debtor
Function s_stmnote_or_debtor(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_or_debtor = WindFunc2("s_stmnote_or_debtor", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TopN_, optionalParams)
End Function

'其他应收款-主要欠款人比例 ,s_stmnote_ordebtorpro
Function s_stmnote_ordebtorpro(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_ordebtorpro = WindFunc2("s_stmnote_ordebtorpro", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TopN_, optionalParams)
End Function

'其他应收款-主要欠款人坏账准备 ,s_stmnote_ordebtorbad
Function s_stmnote_ordebtorbad(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_ordebtorbad = WindFunc2("s_stmnote_ordebtorbad", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TopN_, optionalParams)
End Function

'其他应收款-主要欠款人拖欠原因 ,s_stmnote_ordebtorrs
Function s_stmnote_ordebtorrs(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_ordebtorrs = WindFunc2("s_stmnote_ordebtorrs", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TopN_, optionalParams)
End Function

'其他应收款-主要欠款人拖欠时间 ,s_stmnote_ordebtortime
Function s_stmnote_ordebtortime(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_ordebtortime = WindFunc2("s_stmnote_ordebtortime", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TopN_, optionalParams)
End Function

'业绩说明会召开形式 ,s_fa_Performanceform
Function s_fa_Performanceform(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_fa_Performanceform = WindFunc2("s_fa_performanceform", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'业绩说明会召开渠道 ,s_fa_Performancechan
Function s_fa_Performancechan(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_fa_Performancechan = WindFunc2("s_fa_performancechan", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'增发初始预计募集资金总额 ,s_fellow_expectedcollection
Function s_fellow_expectedcollection(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_fellow_expectedcollection = WindFunc2("s_fellow_expectedcollection", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), Year_, optionalParams)
End Function

'增发最新预计募集资金总额 ,s_fellow_expectedcollection_new
Function s_fellow_expectedcollection_new(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_fellow_expectedcollection_new = WindFunc2("s_fellow_expectedcollection_new", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), Year_, optionalParams)
End Function

'无限售股份质押待购回余量 ,s_share_usp
Function s_share_usp(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_share_usp = WindFunc2("s_share_usp", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'有限售股份质押待购回余量 ,s_share_rsp
Function s_share_rsp(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_share_rsp = WindFunc2("s_share_rsp", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'7日年化收益率(含节假日) ,f_risk_annualintervalyield_inclph
Function f_risk_annualintervalyield_inclph(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_risk_annualintervalyield_inclph = WindFunc2("f_risk_annualintervalyield_inclph", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'IPO问询日期(最新轮次) ,s_ipo_inquirydate_new
Function s_ipo_inquirydate_new(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_ipo_inquirydate_new = WindFunc2("s_ipo_inquirydate_new", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), optionalParams)
End Function

'所属Wind行业指数代码(美股) ,hks_info_indexcode_us
Function hks_info_indexcode_us(WINDCODE_ As Variant, TRADEDATE_ As Variant, TYPE_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_info_indexcode_us = WindFunc2("hks_info_indexcode_us", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(TRADEDATE_), TYPE_, optionalParams)
End Function

'期货合约最小开仓量下单量 ,fut_info_minoq
Function fut_info_minoq(WINDCODE_ As Variant, TRADEDATE_ As Variant, TYPE_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_info_minoq = WindFunc2("fut_info_minoq", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), TYPE_, optionalParams)
End Function

'期货合约最大下单量 ,fut_info_maxoq
Function fut_info_maxoq(WINDCODE_ As Variant, TRADEDATE_ As Variant, TYPE_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_info_maxoq = WindFunc2("fut_info_maxoq", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), TYPE_, optionalParams)
End Function

'净持仓(合约) ,fut_oi_ncoi
Function fut_oi_ncoi(WINDCODE_ As Variant, TRADEDATE_ As Variant, TopN_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_oi_ncoi = WindFunc2("fut_oi_ncoi", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), TopN_, optionalParams)
End Function

'2025/12/12
'大股东权益类型 ,hks_holder_equitytype
Function hks_holder_equitytype(WINDCODE_ As Variant, DEALDATE_ As Variant, TopN_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_holder_equitytype = WindFunc2("hks_holder_equitytype", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(DEALDATE_), TopN_, optionalParams)
End Function

'金融机构分类编码 ,s_info_ficode
Function s_info_ficode(WINDCODE_ As Variant, Level As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_info_ficode = WindFunc2("s_info_ficode", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), Level, optionalParams)
End Function

'正股流通市值 ,cb_anal_underlyingmv
Function cb_anal_underlyingmv(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    cb_anal_underlyingmv = WindFunc2("cb_anal_underlyingmv", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(DEALDATE_), optionalParams)
End Function

'存放中央银行款项-平均利率 ,s_stmnote_ieaibl_1
Function s_stmnote_ieaibl_1(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_ieaibl_1 = WindFunc2("s_stmnote_ieaibl_1", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'存拆放同业及其他金融机构-平均利率 ,s_stmnote_ieaibl_2
Function s_stmnote_ieaibl_2(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_ieaibl_2 = WindFunc2("s_stmnote_ieaibl_2", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'金融投资-平均利率 ,s_stmnote_ieaibl_3
Function s_stmnote_ieaibl_3(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_ieaibl_3 = WindFunc2("s_stmnote_ieaibl_3", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'同业和其他金融机构存放款项-平均利率 ,s_stmnote_ieaibl_4
Function s_stmnote_ieaibl_4(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_ieaibl_4 = WindFunc2("s_stmnote_ieaibl_4", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'应付债券-平均利率 ,s_stmnote_ieaibl_5
Function s_stmnote_ieaibl_5(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_ieaibl_5 = WindFunc2("s_stmnote_ieaibl_5", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

' 2025/12/17
'开盘价(不前推,停牌返回空) ,hq_open_n
Function hq_open_n(WINDCODE_ As Variant, TRADEDATE_ As Variant, AdjustType_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hq_open_n = WindFunc2("hq_open_n", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(TRADEDATE_), AdjustType_, optionalParams)
End Function

'最高价(不前推,停牌返回空) ,hq_high_n
Function hq_high_n(WINDCODE_ As Variant, TRADEDATE_ As Variant, AdjustType_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hq_high_n = WindFunc2("hq_high_n", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(TRADEDATE_), AdjustType_, optionalParams)
End Function

'最低价(不前推,停牌返回空) ,hq_low_n
Function hq_low_n(WINDCODE_ As Variant, TRADEDATE_ As Variant, AdjustType_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hq_low_n = WindFunc2("hq_low_n", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(TRADEDATE_), AdjustType_, optionalParams)
End Function

'收盘价(不前推,停牌返回空) ,hq_close_n
Function hq_close_n(WINDCODE_ As Variant, TRADEDATE_ As Variant, AdjustType_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hq_close_n = WindFunc2("hq_close_n", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(TRADEDATE_), AdjustType_, optionalParams)
End Function

' 2025/12/18
'摘牌换股标的Wind代码 ,s_info_swapwindcode
Function s_info_swapwindcode(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_info_swapwindcode = WindFunc2("s_info_swapwindcode", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), optionalParams)
End Function

'托管资产(国内系统重要性指标) ,s_stmnote_bank_aucd
Function s_stmnote_bank_aucd(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_bank_aucd = WindFunc2("s_stmnote_bank_aucd", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'托管资产(全球系统重要性指标) ,s_stmnote_bank_aucg
Function s_stmnote_bank_aucg(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_bank_aucg = WindFunc2("s_stmnote_bank_aucg", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'是否T+0交易 ,f_info_t0ornot
Function f_info_t0ornot(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_t0ornot = WindFunc2("f_info_t0ornot", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'2025/12/24
'企业倍数(TTM) ,s_val_evebitda
Function s_val_evebitda(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_val_evebitda = WindFunc2("s_val_evebitda", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'企业倍数2(TTM) ,s_val_evebitda2
Function s_val_evebitda2(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_val_evebitda2 = WindFunc2("s_val_evebitda2", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'总资产周转天数 ,hks_fa_assetsturn_day
Function hks_fa_assetsturn_day(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_fa_assetsturn_day = WindFunc2("hks_fa_assetsturn_day", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(REPORTDATE_), optionalParams)
End Function

' 2025/12/31
'N日收盘价 ,s_nq_close
Function s_nq_close(WINDCODE_ As Variant, N_ As Integer, TRADEDATE_ As Variant, AdjustType_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_nq_close = WindFunc2("s_nq_close", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), N_, GetValidDate(TRADEDATE_), AdjustType_, optionalParams)
End Function

' 2026/01/05
'上证固收平台前收盘价 ,b_dq_preclose_ssefi
Function b_dq_preclose_ssefi(WINDCODE_ As Variant, TRADEDATE_ As Variant, PriceType_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_dq_preclose_ssefi = WindFunc2("b_dq_preclose_ssefi", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(TRADEDATE_), PriceType_, optionalParams)
End Function

'上证固收平台前加权均价 ,b_dq_prevwtdavgpice_ssefi
Function b_dq_prevwtdavgpice_ssefi(WINDCODE_ As Variant, TRADEDATE_ As Variant, PriceType_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_dq_prevwtdavgpice_ssefi = WindFunc2("b_dq_prevwtdavgpice_ssefi", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(TRADEDATE_), PriceType_, optionalParams)
End Function

' 2026/01/12
'保荐代表人 ,b_info_sponsrepresent
Function b_info_sponsrepresent(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_sponsrepresent = WindFunc2("b_info_sponsrepresent", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'手续费及佣金净收入:托管及其他受托业务 ,s_stmnote_sec_1555
Function s_stmnote_sec_1555(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_sec_1555 = WindFunc2("s_stmnote_sec_1555", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'名义金额-利率衍生工具(非套期工具) ,s_stmnote_ird_1
Function s_stmnote_ird_1(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_ird_1 = WindFunc2("s_stmnote_ird_1", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'名义金额-权益衍生工具(非套期工具) ,s_stmnote_ird_2
Function s_stmnote_ird_2(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_ird_2 = WindFunc2("s_stmnote_ird_2", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'计算持有本息收益(BC2) ,b_calc_hpyInc
Function b_calc_hpyInc(WINDCODE_ As Variant, BUYDATE_ As Variant, SELLDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_calc_hpyInc = WindFunc2("b_calc_hpyinc", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(BUYDATE_), GetValidDate(SELLDATE_), optionalParams)
End Function

'计算持有资本利得(BC2) ,b_calc_hpygain
Function b_calc_hpygain(WINDCODE_ As Variant, BUYDATE_ As Variant, BUYPRICE_ As Double, SELLDATE_ As Variant, SELLPRICE_ As Double, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_calc_hpygain = WindFunc2("b_calc_hpygain", 5, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(BUYDATE_), BUYPRICE_, GetValidDate(SELLDATE_), SELLPRICE_, optionalParams)
End Function

'期现利差(CTD)(减现货) ,b_tbf_spotspread
Function b_tbf_spotspread(WINDCODE_ As Variant, TYPE_ As String, VENUE_ As String, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_tbf_spotspread = WindFunc2("b_tbf_spotspread", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), TYPE_, VENUE_, GetValidDate(TRADEDATE_), optionalParams)
End Function

'税息折旧及摊销前利润(预测) ,f_info_reitsebitdaf
Function f_info_reitsebitdaf(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_reitsebitdaf = WindFunc2("f_info_reitsebitdaf", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'机构投资者持有份额(排除ETF联接) ,f_holder_institution_holding2
Function f_holder_institution_holding2(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_holder_institution_holding2 = WindFunc2("f_holder_institution_holding2", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'机构投资者持有比例(排除ETF联接) ,f_holder_institution_holdingpct2
Function f_holder_institution_holdingpct2(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_holder_institution_holdingpct2 = WindFunc2("f_holder_institution_holdingpct2", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'机构投资者持有份额(合计,排除ETF联接) ,f_holder_institution_totalholding2
Function f_holder_institution_totalholding2(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_holder_institution_totalholding2 = WindFunc2("f_holder_institution_totalholding2", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'机构投资者持有比例(合计,排除ETF联接) ,f_holder_institution_totalholdingpct2
Function f_holder_institution_totalholdingpct2(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_holder_institution_totalholdingpct2 = WindFunc2("f_holder_institution_totalholdingpct2", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'公允价值变动收益-合计 ,s_stmnote_cfvg_sum
Function s_stmnote_cfvg_sum(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_cfvg_sum = WindFunc2("s_stmnote_cfvg_sum", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'交易性金融资产 ,s_stmnote_cfvg_1
Function s_stmnote_cfvg_1(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_cfvg_1 = WindFunc2("s_stmnote_cfvg_1", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'交易性金融负债 ,s_stmnote_cfvg_2
Function s_stmnote_cfvg_2(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_cfvg_2 = WindFunc2("s_stmnote_cfvg_2", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'衍生金融工具 ,s_stmnote_cfvg_3
Function s_stmnote_cfvg_3(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_cfvg_3 = WindFunc2("s_stmnote_cfvg_3", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'投资性房地产 ,s_stmnote_cfvg_4
Function s_stmnote_cfvg_4(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_cfvg_4 = WindFunc2("s_stmnote_cfvg_4", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'最新分红日期 ,f_div_exdivdate
Function f_div_exdivdate(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_div_exdivdate = WindFunc2("f_div_exdivdate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(DEALDATE_), optionalParams)
End Function

'是否省级专精特新企业 ,s_info_pzjtxornot
Function s_info_pzjtxornot(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_info_pzjtxornot = WindFunc2("s_info_pzjtxornot", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'买入返售金融资产减值损失 ,s_stmnote_cil_9
Function s_stmnote_cil_9(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_cil_9 = WindFunc2("s_stmnote_cil_9", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'融出资金减值损失 ,s_stmnote_cil_10
Function s_stmnote_cil_10(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_cil_10 = WindFunc2("s_stmnote_cil_10", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'应收款项减值损失 ,s_stmnote_cil_11
Function s_stmnote_cil_11(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_cil_11 = WindFunc2("s_stmnote_cil_11", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'应收款项融资减值损失 ,s_stmnote_cil_12
Function s_stmnote_cil_12(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_cil_12 = WindFunc2("s_stmnote_cil_12", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'坏账减值损失 ,s_stmnote_cil_13
Function s_stmnote_cil_13(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_cil_13 = WindFunc2("s_stmnote_cil_13", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'合同资产减值损失 ,s_stmnote_cil_14
Function s_stmnote_cil_14(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_cil_14 = WindFunc2("s_stmnote_cil_14", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'一年内到期的非流动资产减值损失 ,s_stmnote_cil_15
Function s_stmnote_cil_15(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_cil_15 = WindFunc2("s_stmnote_cil_15", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'发放贷款和垫款减值损失 ,s_stmnote_cil_16
Function s_stmnote_cil_16(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_cil_16 = WindFunc2("s_stmnote_cil_16", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'应付短期融资款利息支出 ,s_stmnote_nii_23
Function s_stmnote_nii_23(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_nii_23 = WindFunc2("s_stmnote_nii_23", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'应付债券利息支出 ,s_stmnote_nii_24
Function s_stmnote_nii_24(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_nii_24 = WindFunc2("s_stmnote_nii_24", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

' 2026/01/13
'基金管理人从业人员持有份额总量的数量区间 ,f_holder_fcmpshngs
Function f_holder_fcmpshngs(WINDCODE_ As Variant, REPORTDATE_ As Variant, PERSONNEL_TYPE As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_holder_fcmpshngs = WindFunc2("f_holder_fcmpshngs", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), PERSONNEL_TYPE, optionalParams)
End Function

'估值全价下限(中债) ,b_lower_limitprice
Function b_lower_limitprice(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_lower_limitprice = WindFunc2("b_lower_limitprice", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_), optionalParams)
End Function

'估值全价上限(中债) ,b_upper_limitprice
Function b_upper_limitprice(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_upper_limitprice = WindFunc2("b_upper_limitprice", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_), optionalParams)
End Function

' 2026/01/20
'资产支持证券市值占债券投资市值比 ,f_prt_tamr
Function f_prt_tamr(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_prt_tamr = WindFunc2("f_prt_tamr", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'REITs基金份额询价日期 ,f_info_reitsbkblddt
Function f_info_reitsbkblddt(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_reitsbkblddt = WindFunc2("f_info_reitsbkblddt", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'网下投资方认购份额下限 ,f_info_minfduntoffex
Function f_info_minfduntoffex(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_minfduntoffex = WindFunc2("f_info_minfduntoffex", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'网下投资方认购份额上限 ,f_info_maxfduntoffex
Function f_info_maxfduntoffex(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_maxfduntoffex = WindFunc2("f_info_maxfduntoffex", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'网下投资方认购价格最小变动单位 ,f_info_prctkperfdunt
Function f_info_prctkperfdunt(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_prctkperfdunt = WindFunc2("f_info_prctkperfdunt", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'网下投资方认购份额最小变动单位 ,f_info_minsublotsz
Function f_info_minsublotsz(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_minsublotsz = WindFunc2("f_info_minsublotsz", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'股票投资收益-买卖股票差价收入 ,f_sprdinc_trd
Function f_sprdinc_trd(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_sprdinc_trd = WindFunc2("f_sprdinc_trd", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'股票投资收益-赎回差价收入 ,f_sprdinc_redm
Function f_sprdinc_redm(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_sprdinc_redm = WindFunc2("f_sprdinc_redm", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'股票投资收益-申购差价收入 ,f_sprdinc_sub
Function f_sprdinc_sub(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_sprdinc_sub = WindFunc2("f_sprdinc_sub", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'股票投资收益-证券出借差价收入 ,f_sprdinc_seclend
Function f_sprdinc_seclend(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_sprdinc_seclend = WindFunc2("f_sprdinc_seclend", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'收盘集合竞价成交价 ,s_close_auction_price
Function s_close_auction_price(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_close_auction_price = WindFunc2("s_close_auction_price", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'收盘集合竞价成交量 ,s_close_auction_volume
Function s_close_auction_volume(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_close_auction_volume = WindFunc2("s_close_auction_volume", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'收盘集合竞价成交额 ,s_close_auction_amount
Function s_close_auction_amount(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_close_auction_amount = WindFunc2("s_close_auction_amount", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'区间回购股份注销数量 ,s_cac_repocshares
Function s_cac_repocshares(WINDCODE_ As Variant, StartDate_ As Variant, DATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_cac_repocshares = WindFunc2("s_cac_repocshares", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(StartDate_), GetValidDate(DATE_), optionalParams)
End Function

'开盘集合竞价成交价(分时段) ,s_open_auction_price_t
Function s_open_auction_price_t(WINDCODE_ As Variant, TRADEDATE_ As Variant, SESSION_TYPE_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_open_auction_price_t = WindFunc2("s_open_auction_price_t", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), SESSION_TYPE_, optionalParams)
End Function

'开盘集合竞价成交量(分时段) ,s_open_auction_volume_t
Function s_open_auction_volume_t(WINDCODE_ As Variant, TRADEDATE_ As Variant, SESSION_TYPE_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_open_auction_volume_t = WindFunc2("s_open_auction_volume_t", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), SESSION_TYPE_, optionalParams)
End Function

'开盘集合竞价成交额(分时段) ,s_open_auction_amount_t
Function s_open_auction_amount_t(WINDCODE_ As Variant, TRADEDATE_ As Variant, SESSION_TYPE_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_open_auction_amount_t = WindFunc2("s_open_auction_amount_t", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), SESSION_TYPE_, optionalParams)
End Function

'未来3年净利润复合年增长率 ,hks_est_cagr_np
Function hks_est_cagr_np(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_est_cagr_np = WindFunc2("hks_est_cagr_np", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'跟踪误差(跟踪指数,年化) ,f_risk_annutrackerror_index
Function f_risk_annutrackerror_index(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_risk_annutrackerror_index = WindFunc2("f_risk_annutrackerror_index", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(StartDate_), GetValidDate(EndDate_), optionalParams)
End Function

' 2026/01/21
'信用保护费首次支付日 ,b_info_fpdocreditprofee
Function b_info_fpdocreditprofee(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_info_fpdocreditprofee = WindFunc2("b_info_fpdocreditprofee", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'首发承销费用 ,hks_ipo_ufee
Function hks_ipo_ufee(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_ipo_ufee = WindFunc2("hks_ipo_ufee", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), optionalParams)
End Function

'首发保荐费用 ,hks_ipo_sfee
Function hks_ipo_sfee(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_ipo_sfee = WindFunc2("hks_ipo_sfee", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), optionalParams)
End Function

'单季度.现金分派率 ,f_qanal_reits_cashrate
Function f_qanal_reits_cashrate(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_qanal_reits_cashrate = WindFunc2("f_qanal_reits_cashrate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

' 2026/01/26
'预计可回收金额 ,b_abs_expectrecoveramount
Function b_abs_expectrecoveramount(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_abs_expectrecoveramount = WindFunc2("b_abs_expectrecoveramount", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'基金管理人注册地所属行政区划 ,f_info_corpadmindivision
Function f_info_corpadmindivision(WINDCODE_ As Variant, DIVISION_TYPE_ As Integer, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_corpadmindivision = WindFunc2("f_info_corpadmindivision", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), DIVISION_TYPE_, GetValidDate(TRADEDATE_), optionalParams)
End Function

'基金申购限额说明 ,f_info_sublim
Function f_info_sublim(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_sublim = WindFunc2("f_info_sublim", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'基金认购限额说明 ,f_info_applim
Function f_info_applim(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_applim = WindFunc2("f_info_applim", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'在建工程合计账面余额 ,s_stmnote_cip_1
Function s_stmnote_cip_1(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_cip_1 = WindFunc2("s_stmnote_cip_1", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'在建工程合计减值准备 ,s_stmnote_cip_2
Function s_stmnote_cip_2(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_cip_2 = WindFunc2("s_stmnote_cip_2", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'在建工程合计账面价值 ,s_stmnote_cip_3
Function s_stmnote_cip_3(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_cip_3 = WindFunc2("s_stmnote_cip_3", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'最小价格变动单位 ,s_info_mupc
Function s_info_mupc(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_info_mupc = WindFunc2("s_info_mupc", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), optionalParams)
End Function

'基金增值服务费率(支持历史) ,f_info_valadsfeef
Function f_info_valadsfeef(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_valadsfeef = WindFunc2("f_info_valadsfeef", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'不良ABS预期回收比率(占入池资产总额比) ,b_abs_expreconasset
Function b_abs_expreconasset(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_abs_expreconasset = WindFunc2("b_abs_expreconasset", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_), optionalParams)
End Function

'循环期起始日 ,b_abs_revstartdt
Function b_abs_revstartdt(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_abs_revstartdt = WindFunc2("b_abs_revstartdt", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'基金投资策略 ,f_info_investstrategy2
Function f_info_investstrategy2(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_investstrategy2 = WindFunc2("f_info_investstrategy2", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'处置证券投资收到的现金净额 ,f_stm_cs_reits_ntcshrvddsinv
Function f_stm_cs_reits_ntcshrvddsinv(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_stm_cs_reits_ntcshrvddsinv = WindFunc2("f_stm_cs_reits_ntcshrvddsinv", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'买入返售金融资产净减少额 ,f_stm_cs_reits_ntdecfinarsl
Function f_stm_cs_reits_ntdecfinarsl(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_stm_cs_reits_ntdecfinarsl = WindFunc2("f_stm_cs_reits_ntdecfinarsl", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'取得证券投资支付的现金净额 ,f_stm_cs_reits_ntcshpdacsinv
Function f_stm_cs_reits_ntcshpdacsinv(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_stm_cs_reits_ntcshpdacsinv = WindFunc2("f_stm_cs_reits_ntcshpdacsinv", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'买入返售金融资产净增加额 ,f_stm_cs_reits_ntincfinarsl
Function f_stm_cs_reits_ntincfinarsl(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_stm_cs_reits_ntincfinarsl = WindFunc2("f_stm_cs_reits_ntincfinarsl", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'认购/申购收到的现金 ,f_stm_cs_reits_cshrvdsubcon
Function f_stm_cs_reits_cshrvdsubcon(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_stm_cs_reits_cshrvdsubcon = WindFunc2("f_stm_cs_reits_cshrvdsubcon", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'偿还借款支付的现金 ,f_stm_cs_reits_cshpdrpbrw
Function f_stm_cs_reits_cshpdrpbrw(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_stm_cs_reits_cshpdrpbrw = WindFunc2("f_stm_cs_reits_cshpdrpbrw", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'持有资产支持证券名称 ,f_info_reitsabsname
Function f_info_reitsabsname(WINDCODE_ As Variant, TopN As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_reitsabsname = WindFunc2("f_info_reitsabsname", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), TopN, optionalParams)
End Function

'持有资产支持证券代码 ,f_info_reitsabscode
Function f_info_reitsabscode(WINDCODE_ As Variant, TopN As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_reitsabscode = WindFunc2("f_info_reitsabscode", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), TopN, optionalParams)
End Function

'资产运营管理机构所在省份 ,f_info_reits_amprov
Function f_info_reits_amprov(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_reits_amprov = WindFunc2("f_info_reits_amprov", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

'资产运营管理机构所在城市 ,f_info_reits_amcity
Function f_info_reits_amcity(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_reits_amcity = WindFunc2("f_info_reits_amcity", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), optionalParams)
End Function

' 2026/02/03
'CUSIP对应Wind代码 ,cusip_windcode
Function cusip_windcode(CUSIP_ As String, ExchangeType_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    cusip_windcode = WindFunc2("cusip_windcode", 2, 1, CUSIP_, ExchangeType_, optionalParams)
End Function

'区间日均收盘价 ,s_pq_avgclose
Function s_pq_avgclose(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, AdjustType_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_pq_avgclose = WindFunc2("s_pq_avgclose", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(StartDate_), GetValidDate(EndDate_), AdjustType_, optionalParams)
End Function

'资本性支出(公布值) ,hks_fa_ce
Function hks_fa_ce(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_fa_ce = WindFunc2("hks_fa_ce", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'基金经理(兼任私募) ,f_info_manager_pamp
Function f_info_manager_pamp(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_manager_pamp = WindFunc2("f_info_manager_pamp", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), TopN, optionalParams)
End Function

'兼任私募产品数 ,f_info_manager_pampno
Function f_info_manager_pampno(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_manager_pampno = WindFunc2("f_info_manager_pampno", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), TopN, optionalParams)
End Function

'兼任私募产品规模 ,f_info_manager_pampna
Function f_info_manager_pampna(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_manager_pampna = WindFunc2("f_info_manager_pampna", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), TopN, optionalParams)
End Function

'不良ABS本期间本息回收金额 ,b_abs_nplcurpirecamt
Function b_abs_nplcurpirecamt(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_abs_nplcurpirecamt = WindFunc2("b_abs_nplcurpirecamt", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_), optionalParams)
End Function

'共同债务人 ,b_abs_codebtors
Function b_abs_codebtors(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_abs_codebtors = WindFunc2("b_abs_codebtors", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'
'基金净值日期 ,f_nav_date2
Function f_nav_date2(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_nav_date2 = WindFunc2("f_nav_date2", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(DEALDATE_), optionalParams)
End Function

'普通股股东年度现金分红比例 ,s_div_ratiocs
Function s_div_ratiocs(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_div_ratiocs = WindFunc2("s_div_ratiocs", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), Year_, optionalParams)
End Function

'普通股股东年度现金分红比例(公告) ,s_div_ratiocsa
Function s_div_ratiocsa(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_div_ratiocsa = WindFunc2("s_div_ratiocsa", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), Year_, optionalParams)
End Function

'普通股股东年度现金分红比例(已宣告) ,s_div_ratiocsd
Function s_div_ratiocsd(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_div_ratiocsd = WindFunc2("s_div_ratiocsd", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), Year_, optionalParams)
End Function

'普通股股东年度现金分红比例(已宣告,剔除特别派息) ,s_div_ratiocsd_ex
Function s_div_ratiocsd_ex(WINDCODE_ As Variant, Year_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_div_ratiocsd_ex = WindFunc2("s_div_ratiocsd_ex", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), Year_, optionalParams)
End Function

'单一投资者报告期初持有份额 ,f_holder_begbalindinv
Function f_holder_begbalindinv(WINDCODE_ As Variant, REPORTDATE_ As Variant, Year_ As Integer, InvestorType_ As String, Number_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_holder_begbalindinv = WindFunc2("f_holder_begbalindinv", 5, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), Year_, InvestorType_, Number_, optionalParams)
End Function

'单一投资者报告期内申购持有份额 ,f_holder_subrptper
Function f_holder_subrptper(WINDCODE_ As Variant, REPORTDATE_ As Variant, Year_ As Integer, InvestorType_ As String, Number_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_holder_subrptper = WindFunc2("f_holder_subrptper", 5, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), Year_, InvestorType_, Number_, optionalParams)
End Function

'单一投资者报告期内赎回持有份额 ,f_holder_redmrptper
Function f_holder_redmrptper(WINDCODE_ As Variant, REPORTDATE_ As Variant, Year_ As Integer, InvestorType_ As String, Number_ As Integer, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_holder_redmrptper = WindFunc2("f_holder_redmrptper", 5, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), Year_, InvestorType_, Number_, optionalParams)
End Function

'报告期总申购份额(合计) ,f_unit_purchasetot
Function f_unit_purchasetot(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_unit_purchasetot = WindFunc2("f_unit_purchasetot", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'报告期总赎回份额(合计) ,f_unit_redemptiontot
Function f_unit_redemptiontot(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_unit_redemptiontot = WindFunc2("f_unit_redemptiontot", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'报告期申购赎回净额(合计) ,f_unit_netpurchasetot
Function f_unit_netpurchasetot(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_unit_netpurchasetot = WindFunc2("f_unit_netpurchasetot", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'科创属性评价标准 ,s_ipo_starposi
Function s_ipo_starposi(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_ipo_starposi = WindFunc2("s_ipo_starposi", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), optionalParams)
End Function

'境外业务成本 ,s_stmnote_seg_1502
Function s_stmnote_seg_1502(WINDCODE_ As Variant, REPORTDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_seg_1502 = WindFunc2("s_stmnote_seg_1502", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), optionalParams)
End Function

'2026/03/09
'不良ABS实际回收比率(占入池资产总额比) ,b_abs_rectopool
Function b_abs_rectopool(WINDCODE_ As Variant, DEALDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_abs_rectopool = WindFunc2("b_abs_rectopool", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_), optionalParams)
End Function

'纳入陆股通日期 ,s_info_cnscdate
Function s_info_cnscdate(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_info_cnscdate = WindFunc2("s_info_cnscdate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'基金业协会编码提取Wind代码 ,amaccode_windcode
Function amaccode_windcode(SECNAME_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    amaccode_windcode = WindFunc2("amaccode_windcode", 1, 1, SECNAME_, optionalParams, Null, Null, Null, Null, Null)
End Function

'担保人(对资产池) ,b_abs_guarassetpool
Function b_abs_guarassetpool(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_abs_guarassetpool = WindFunc2("b_abs_guarassetpool", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'差额支付承诺人(对资产池) ,b_abs_shortfallpay
Function b_abs_shortfallpay(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_abs_shortfallpay = WindFunc2("b_abs_shortfallpay", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'流动性支持承诺人(对资产池) ,b_abs_liquiditysup
Function b_abs_liquiditysup(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_abs_liquiditysup = WindFunc2("b_abs_liquiditysup", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'已重组贷款 ,s_stmnote_bank_rl
Function s_stmnote_bank_rl(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_stmnote_bank_rl = WindFunc2("s_stmnote_bank_rl", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, optionalParams)
End Function

'资金保管机构 ,b_abs_agency_custodian
Function b_abs_agency_custodian(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_abs_agency_custodian = WindFunc2("b_abs_agency_custodian", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'清仓回购条款 ,b_abs_clrprchs
Function b_abs_clrprchs(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_abs_clrprchs = WindFunc2("b_abs_clrprchs", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams)
End Function

'2026/03/18
'期货合约初始保证金 ,fut_info_initargin
Function fut_info_initargin(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    fut_info_initargin = WindFunc2("fut_info_initargin", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams)
End Function

'2026/03/26
'基准货币名称 ,b_base_currency
Function b_base_currency(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_base_currency = WindFunc2("b_base_currency", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams, Null, Null, Null, Null, Null)
End Function

'计价货币名称 ,b_quote_currency
Function b_quote_currency(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_quote_currency = WindFunc2("b_quote_currency", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams, Null, Null, Null, Null, Null)
End Function

'货币对名称 ,b_currency_pair
Function b_currency_pair(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_currency_pair = WindFunc2("b_currency_pair", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams, Null, Null, Null, Null, Null)
End Function

'外汇牌价来源 ,b_fx_source
Function b_fx_source(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_fx_source = WindFunc2("b_fx_source", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), optionalParams, Null, Null, Null, Null, Null)
End Function

'中间价 ,b_mid_rate
Function b_mid_rate(WINDCODE_ As Variant, TRADEDATE_ As Variant, ForeignExchange_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_mid_rate = WindFunc2("b_mid_rate", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(TRADEDATE_), ForeignExchange_, optionalParams, Null, Null, Null, Null)
End Function

'汇买价 ,b_buy_rate_transfer
Function b_buy_rate_transfer(WINDCODE_ As Variant, TRADEDATE_ As Variant, ForeignExchange_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_buy_rate_transfer = WindFunc2("b_buy_rate_transfer", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(TRADEDATE_), ForeignExchange_, optionalParams, Null, Null, Null, Null)
End Function

'钞买价 ,b_buy_rate_cash
Function b_buy_rate_cash(WINDCODE_ As Variant, TRADEDATE_ As Variant, ForeignExchange_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_buy_rate_cash = WindFunc2("b_buy_rate_cash", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(TRADEDATE_), ForeignExchange_, optionalParams, Null, Null, Null, Null)
End Function

'汇卖价 ,b_sell_rate_transfer
Function b_sell_rate_transfer(WINDCODE_ As Variant, TRADEDATE_ As Variant, ForeignExchange_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_sell_rate_transfer = WindFunc2("b_sell_rate_transfer", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(TRADEDATE_), ForeignExchange_, optionalParams, Null, Null, Null, Null)
End Function

'钞卖价 ,b_sell_rate_cash
Function b_sell_rate_cash(WINDCODE_ As Variant, TRADEDATE_ As Variant, ForeignExchange_ As String, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    b_sell_rate_cash = WindFunc2("b_sell_rate_cash", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(TRADEDATE_), ForeignExchange_, optionalParams, Null, Null, Null, Null)
End Function

'融资净买入额 ,s_margin_purchasewithborrowedmoney_net
Function s_margin_purchasewithborrowedmoney_net(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_margin_purchasewithborrowedmoney_net = WindFunc2("s_margin_purchasewithborrowedmoney_net", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), optionalParams, Null, Null, Null)
End Function

'首发行业顾问 ,hks_ipo_industrycons
Function hks_ipo_industrycons(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    hks_ipo_industrycons = WindFunc2("hks_ipo_industrycons", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), optionalParams, Null, Null, Null, Null, Null)
End Function

'2026/3/31
'ETF申购佣金费率 ,f_info_etfsubcommrate
Function f_info_etfsubcommrate(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_etfsubcommrate = WindFunc2("f_info_etfsubcommrate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams, Null, Null, Null, Null)
End Function

'ETF赎回佣金费率 ,f_info_etfredcommrate
Function f_info_etfredcommrate(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    f_info_etfredcommrate = WindFunc2("f_info_etfredcommrate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_), optionalParams, Null, Null, Null, Null)
End Function

'最新报告期 ,s_fa_latelyrd_bts
Function s_fa_latelyrd_bts(WINDCODE_ As Variant, TRADEDATE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_fa_latelyrd_bts = WindFunc2("s_fa_latelyrd_bts", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), optionalParams, Null, Null, Null, Null)
End Function

'首发保荐机构项目组成员 ,s_ipo_sponsor_member
Function s_ipo_sponsor_member(WINDCODE_ As Variant, ParamArray Paramset() As Variant) As Variant
    Dim optionalParams As Variant
    optionalParams = Paramset
    s_ipo_sponsor_member = WindFunc2("s_ipo_sponsor_member", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), optionalParams, Null, Null, Null, Null, Null)
End Function

