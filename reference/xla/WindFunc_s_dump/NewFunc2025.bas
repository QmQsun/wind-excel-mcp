Attribute VB_Name = "NewFunc2025"
'2025/01/21
'ËùÊôºãÉúÐÐÒµ´úÂë ,hks_info_industry_hscode
Function hks_info_industry_hscode(WINDCODE_ As Variant, TYPE_ As Integer) As Variant
    hks_info_industry_hscode = WindFunc("hks_info_industry_hscode", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), TYPE_)
End Function

'ËùÊô¹ÒÅÆ±ê×¼(Ö§³ÖÀúÊ·) ,s_neeq_standard2
Function s_neeq_standard2(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    s_neeq_standard2 = WindFunc("s_neeq_standard2", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_))
End Function

'½»Ò×Ëù×îÐÂÈ·ÈÏÎÄ¼þÎÄºÅ ,b_elcd_number
Function b_elcd_number(WINDCODE_ As Variant) As Variant
    b_elcd_number = WindFunc("b_elcd_number", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"))
End Function

'¾³ÄÚ´úÀíÈË ,f_info_recognitionrep
Function f_info_recognitionrep(WINDCODE_ As Variant) As Variant
    f_info_recognitionrep = WindFunc("f_info_recognitionrep", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"))
End Function

'ESG¶ÀÁ¢±¨¸æ·¢²¼ÈÕÆÚ ,s_esg_reptdate_wind
Function s_esg_reptdate_wind(WINDCODE_ As Variant, REPORTDATE_ As Variant) As Variant
    s_esg_reptdate_wind = WindFunc("s_esg_reptdate_wind", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_))
End Function

'½»Ò×ÐÔ½ðÈÚ×Ê²ú(ºÏ¼Æ) ,s_stmnote_tfatotal
Function s_stmnote_tfatotal(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_tfatotal = WindFunc("s_stmnote_tfatotal", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_tfatotal) <> vbString Then
      s_stmnote_tfatotal = s_stmnote_tfatotal / UnitVal_
    End If
End Function

'½»Ò×ÐÔ½ðÈÚ×Ê²ú-¹ÉÆ±/¹ÉÈ¨ ,s_stmnote_tfa_1
Function s_stmnote_tfa_1(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_tfa_1 = WindFunc("s_stmnote_tfa_1", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_tfa_1) <> vbString Then
      s_stmnote_tfa_1 = s_stmnote_tfa_1 / UnitVal_
    End If
End Function

'½»Ò×ÐÔ½ðÈÚ×Ê²ú-¹ó½ðÊô ,s_stmnote_tfa_2
Function s_stmnote_tfa_2(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_tfa_2 = WindFunc("s_stmnote_tfa_2", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_tfa_2) <> vbString Then
      s_stmnote_tfa_2 = s_stmnote_tfa_2 / UnitVal_
    End If
End Function

'½»Ò×ÐÔ½ðÈÚ×Ê²ú-»ù½ð(ºÏ¼Æ) ,s_stmnote_tfa_3
Function s_stmnote_tfa_3(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_tfa_3 = WindFunc("s_stmnote_tfa_3", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_tfa_3) <> vbString Then
      s_stmnote_tfa_3 = s_stmnote_tfa_3 / UnitVal_
    End If
End Function

'½»Ò×ÐÔ½ðÈÚ×Ê²ú-»ù½ð(ÆäËû) ,s_stmnote_tfa_4
Function s_stmnote_tfa_4(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_tfa_4 = WindFunc("s_stmnote_tfa_4", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_tfa_4) <> vbString Then
      s_stmnote_tfa_4 = s_stmnote_tfa_4 / UnitVal_
    End If
End Function

'½»Ò×ÐÔ½ðÈÚ×Ê²ú-Ë½Ä¼»ù½ð ,s_stmnote_tfa_5
Function s_stmnote_tfa_5(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_tfa_5 = WindFunc("s_stmnote_tfa_5", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_tfa_5) <> vbString Then
      s_stmnote_tfa_5 = s_stmnote_tfa_5 / UnitVal_
    End If
End Function

'½»Ò×ÐÔ½ðÈÚ×Ê²ú-¹«Ä¼»ù½ð ,s_stmnote_tfa_6
Function s_stmnote_tfa_6(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_tfa_6 = WindFunc("s_stmnote_tfa_6", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_tfa_6) <> vbString Then
      s_stmnote_tfa_6 = s_stmnote_tfa_6 / UnitVal_
    End If
End Function

'½»Ò×ÐÔ½ðÈÚ×Ê²ú-Æ±¾Ý ,s_stmnote_tfa_7
Function s_stmnote_tfa_7(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_tfa_7 = WindFunc("s_stmnote_tfa_7", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_tfa_7) <> vbString Then
      s_stmnote_tfa_7 = s_stmnote_tfa_7 / UnitVal_
    End If
End Function

'½»Ò×ÐÔ½ðÈÚ×Ê²ú-ÆäËû ,s_stmnote_tfa_8
Function s_stmnote_tfa_8(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_tfa_8 = WindFunc("s_stmnote_tfa_8", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_tfa_8) <> vbString Then
      s_stmnote_tfa_8 = s_stmnote_tfa_8 / UnitVal_
    End If
End Function

'½»Ò×ÐÔ½ðÈÚ×Ê²ú-È¨Òæ¹¤¾ß ,s_stmnote_tfa_9
Function s_stmnote_tfa_9(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_tfa_9 = WindFunc("s_stmnote_tfa_9", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_tfa_9) <> vbString Then
      s_stmnote_tfa_9 = s_stmnote_tfa_9 / UnitVal_
    End If
End Function

'½»Ò×ÐÔ½ðÈÚ×Ê²ú-Õ®È¯/Õ®Îñ ,s_stmnote_tfa_10
Function s_stmnote_tfa_10(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_tfa_10 = WindFunc("s_stmnote_tfa_10", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_tfa_10) <> vbString Then
      s_stmnote_tfa_10 = s_stmnote_tfa_10 / UnitVal_
    End If
End Function

'½»Ò×ÐÔ½ðÈÚ×Ê²ú-ÐÅÍÐ ,s_stmnote_tfa_11
Function s_stmnote_tfa_11(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_tfa_11 = WindFunc("s_stmnote_tfa_11", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_tfa_11) <> vbString Then
      s_stmnote_tfa_11 = s_stmnote_tfa_11 / UnitVal_
    End If
End Function

'½»Ò×ÐÔ½ðÈÚ×Ê²ú-Àí²Æ²úÆ· ,s_stmnote_tfa_12
Function s_stmnote_tfa_12(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_tfa_12 = WindFunc("s_stmnote_tfa_12", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_tfa_12) <> vbString Then
      s_stmnote_tfa_12 = s_stmnote_tfa_12 / UnitVal_
    End If
End Function

'½»Ò×ÐÔ½ðÈÚ×Ê²ú-ÓÀÐøÕ®/ÓÅÏÈ¹É ,s_stmnote_tfa_13
Function s_stmnote_tfa_13(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_tfa_13 = WindFunc("s_stmnote_tfa_13", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_tfa_13) <> vbString Then
      s_stmnote_tfa_13 = s_stmnote_tfa_13 / UnitVal_
    End If
End Function

'½»Ò×ÐÔ½ðÈÚ×Ê²ú-×Ê¹Ü²úÆ· ,s_stmnote_tfa_14
Function s_stmnote_tfa_14(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_tfa_14 = WindFunc("s_stmnote_tfa_14", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_tfa_14) <> vbString Then
      s_stmnote_tfa_14 = s_stmnote_tfa_14 / UnitVal_
    End If
End Function

'½»Ò×ÐÔ½ðÈÚ×Ê²ú-·ÇÉÏÊÐ¹ÉÈ¨ ,s_stmnote_tfa_15
Function s_stmnote_tfa_15(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_tfa_15 = WindFunc("s_stmnote_tfa_15", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_tfa_15) <> vbString Then
      s_stmnote_tfa_15 = s_stmnote_tfa_15 / UnitVal_
    End If
End Function
'2025/02/06
'Ö¸¶¨ÈÕÆÚµ£±£Óà¶î ,b_info_spedatguabal
Function b_info_spedatguabal(WINDCODE_ As Variant, Year_ As Integer, P1_ As Integer, Grarantee_ As String, Optional UnitVal_ As Double = 1) As Variant
    b_info_spedatguabal = WindFunc("b_info_spedatguabal", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Year_, P1_, Grarantee_)
    If VarType(b_info_spedatguabal) <> vbString Then
      b_info_spedatguabal = b_info_spedatguabal / UnitVal_
    End If
End Function

'2025/2/20
'ÓÐÐ§×¨Àû×ÜÊý ,hks_esg_invention
Function hks_esg_invention(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    hks_esg_invention = WindFunc("hks_esg_invention", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(TRADEDATE_))
End Function

'ÐÂÒµÎñ¼ÛÖµÂÊ(ÊÙÏÕ) ,s_stmnote_insur_21
Function s_stmnote_insur_21(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte) As Variant
    s_stmnote_insur_21 = WindFunc("s_stmnote_insur_21", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
End Function

'·ÑÓÃ»¯ÑÐ·¢Ö§³ö ,s_stmnote_rdeco
Function s_stmnote_rdeco(WINDCODE_ As Variant, REPORTDATE_ As Variant, Optional TYPE_ As Byte = 1, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_rdeco = WindFunc("s_stmnote_rdeco", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_rdeco) <> vbString Then
      s_stmnote_rdeco = s_stmnote_rdeco / UnitVal_
    End If
End Function

'×Ê±¾»¯ÑÐ·¢Ö§³ö ,s_stmnote_rdeca
Function s_stmnote_rdeca(WINDCODE_ As Variant, REPORTDATE_ As Variant, Optional TYPE_ As Byte = 1, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_rdeca = WindFunc("s_stmnote_rdeca", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_rdeca) <> vbString Then
      s_stmnote_rdeca = s_stmnote_rdeca / UnitVal_
    End If
End Function

'ÑÐ·¢Ö§³ö-¹¤×ÊÐ½³ê ,s_stmnote_rdes
Function s_stmnote_rdes(WINDCODE_ As Variant, REPORTDATE_ As Variant, Optional TYPE_ As Byte = 1, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_rdes = WindFunc("s_stmnote_rdes", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_rdes) <> vbString Then
      s_stmnote_rdes = s_stmnote_rdes / UnitVal_
    End If
End Function

'ÑÐ·¢Ö§³ö-ÕÛ¾ÉÌ¯Ïú ,s_stmnote_rded
Function s_stmnote_rded(WINDCODE_ As Variant, REPORTDATE_ As Variant, Optional TYPE_ As Byte = 1, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_rded = WindFunc("s_stmnote_rded", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_rded) <> vbString Then
      s_stmnote_rded = s_stmnote_rded / UnitVal_
    End If
End Function

'ÑÐ·¢Ö§³ö-²ÄÁÏ¡¢È¼ÁÏºÍ¶¯Á¦·Ñ ,s_stmnote_rdemfp
Function s_stmnote_rdemfp(WINDCODE_ As Variant, REPORTDATE_ As Variant, Optional TYPE_ As Byte = 1, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_rdemfp = WindFunc("s_stmnote_rdemfp", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_rdemfp) <> vbString Then
      s_stmnote_rdemfp = s_stmnote_rdemfp / UnitVal_
    End If
End Function

'ÑÐ·¢Ö§³ö-Ö±½ÓÍ¶Èë ,s_stmnote_rdedi
Function s_stmnote_rdedi(WINDCODE_ As Variant, REPORTDATE_ As Variant, Optional TYPE_ As Byte = 1, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_rdedi = WindFunc("s_stmnote_rdedi", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_rdedi) <> vbString Then
      s_stmnote_rdedi = s_stmnote_rdedi / UnitVal_
    End If
End Function

'ÑÐ·¢Ö§³ö-ÆäËû ,s_stmnote_rdeo
Function s_stmnote_rdeo(WINDCODE_ As Variant, REPORTDATE_ As Variant, Optional TYPE_ As Byte = 1, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_rdeo = WindFunc("s_stmnote_rdeo", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_rdeo) <> vbString Then
      s_stmnote_rdeo = s_stmnote_rdeo / UnitVal_
    End If
End Function

'Nµ²Æ½ÖµÆÚÈ¨´úÂë ,w_info_nth_atmcode
Function w_info_nth_atmcode(WINDCODE_ As Variant, TRADEDATE_ As Variant, OptionExpir_ As Variant, OptionType_ As String, StrikeRank_ As Integer, AdjustmentState_ As String, Exercisetype_ As String, TermType_ As String, Multipliertype As String) As Variant
    w_info_nth_atmcode = WindFunc("w_info_nth_atmcode", 9, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), GetValidDate(OptionExpir_), OptionType_, StrikeRank_, AdjustmentState_, Exercisetype_, TermType_, Multipliertype)
End Function

'ÊÐ¾»ÂÊPB(LF,ÖÐÎ»Êý) ,i_val_pb_median
Function i_val_pb_median(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    i_val_pb_median = WindFunc("i_val_pb_median", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "I"), GetValidDate(TRADEDATE_))
End Function

'ÁªÏ¯È«ÇòÐ­µ÷ÈË(º£Íâ) ,b_agency_coordinator
Function b_agency_coordinator(WINDCODE_ As Variant) As Variant
    b_agency_coordinator = WindFunc("b_agency_coordinator", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"))
End Function

'ÖÕÖ¹ÉÏÊÐÔ­Òò ,s_info_delistreason
Function s_info_delistreason(WINDCODE_ As Variant) As Variant
    s_info_delistreason = WindFunc("s_info_delistreason", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"))
End Function

'±¸ÓÃÐÅÓÃÖ¤Ìá¹©·½ ,b_agency_sblc
Function b_agency_sblc(WINDCODE_ As Variant) As Variant
    b_agency_sblc = WindFunc("b_agency_sblc", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"))
End Function

'¾»×Ê²ú¸ºÕ®ÂÊ ,s_stmnote_sec_9
Function s_stmnote_sec_9(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte) As Variant
    s_stmnote_sec_9 = WindFunc("s_stmnote_sec_9", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
End Function

'ÒªÔ¼ÆðÊ¼ÈÕÆÚ ,b_info_startdateoffer
Function b_info_startdateoffer(WINDCODE_ As Variant, DEALDATE_ As Variant) As Variant
    b_info_startdateoffer = WindFunc("b_info_startdateoffer", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_))
End Function

'ÒªÔ¼½ØÖ¹ÈÕÆÚ ,b_info_offerddl
Function b_info_offerddl(WINDCODE_ As Variant, DEALDATE_ As Variant) As Variant
    b_info_offerddl = WindFunc("b_info_offerddl", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_))
End Function

'ÒªÔ¼×¢ÏúÈÕ ,b_info_offercncltndate
Function b_info_offercncltndate(WINDCODE_ As Variant, DEALDATE_ As Variant) As Variant
    b_info_offercncltndate = WindFunc("b_info_offercncltndate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_))
End Function

'ÒªÔ¼½ð¶î ,b_info_offeramt
Function b_info_offeramt(WINDCODE_ As Variant, DEALDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    b_info_offeramt = WindFunc("b_info_offeramt", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_))
    If VarType(b_info_offeramt) <> vbString Then
      b_info_offeramt = b_info_offeramt / UnitVal_
    End If
End Function

'Î´ÒªÔ¼½ð¶î ,b_info_unofferamt
Function b_info_unofferamt(WINDCODE_ As Variant, DEALDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    b_info_unofferamt = WindFunc("b_info_unofferamt", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_))
    If VarType(b_info_unofferamt) <> vbString Then
      b_info_unofferamt = b_info_unofferamt / UnitVal_
    End If
End Function

'ÒªÔ¼ÊÕ¹º¼Û¸ñÈ«¼Û ,b_info_fullofferacqpx
Function b_info_fullofferacqpx(WINDCODE_ As Variant, DEALDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    b_info_fullofferacqpx = WindFunc("b_info_fullofferacqpx", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_))
    If VarType(b_info_fullofferacqpx) <> vbString Then
      b_info_fullofferacqpx = b_info_fullofferacqpx / UnitVal_
    End If
End Function

'ÒªÔ¼ÊÕ¹º¼Û¸ñ¾»¼Û ,b_info_netofferacqpx
Function b_info_netofferacqpx(WINDCODE_ As Variant, DEALDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    b_info_netofferacqpx = WindFunc("b_info_netofferacqpx", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_))
    If VarType(b_info_netofferacqpx) <> vbString Then
      b_info_netofferacqpx = b_info_netofferacqpx / UnitVal_
    End If
End Function

'ÒªÔ¼Ê±¼ä ,b_info_offertime
Function b_info_offertime(WINDCODE_ As Variant, DEALDATE_ As Variant) As Variant
    b_info_offertime = WindFunc("b_info_offertime", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_))
End Function

'Äê¶ÈÏÖ½ð·Öºì´ÎÊý(ÒÑÐû¸æ) ,hks_div_freqard
Function hks_div_freqard(WINDCODE_ As Variant, Year_ As Integer) As Variant
    hks_div_freqard = WindFunc("hks_div_freqard", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), Year_)
End Function

' 2025/02/27
'Õ®È¯ÆÚÏÞ(ÎÄ×Ö/¼ÓÈ¨) ,b_info_term3
Function b_info_term3(WINDCODE_ As Variant) As Variant
    b_info_term3 = WindFunc("b_info_term3", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"))
End Function

'DeltaÆ½ÖµÆÚÈ¨´úÂë ,w_info_delta_atmcode
Function w_info_delta_atmcode(WINDCODE_ As Variant, TRADEDATE_ As Variant, OptionalExpir_ As Variant, OptionType_ As String, Delta_ As Double, AdjustmentState_ As String, Exercisetype_ As String, TermType_ As String, Multipliertype_ As String) As Variant
    w_info_delta_atmcode = WindFunc("w_info_delta_atmcode", 9, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), GetValidDate(OptionalExpir_), OptionType_, Delta_, AdjustmentState_, Exercisetype_, TermType_, Multipliertype_)
End Function

'ËùÊôSICÐÐÒµÃû³Æ(ÃÀ¹É) ,hks_info_industry_sic
Function hks_info_industry_sic(WINDCODE_ As Variant, TRADEDATE_ As Variant, TYPE_ As Integer) As Variant
    hks_info_industry_sic = WindFunc("hks_info_industry_sic", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(TRADEDATE_), TYPE_)
End Function

'ËùÊôSICÐÐÒµ´úÂë(ÃÀ¹É) ,hks_info_industry_siccode
Function hks_info_industry_siccode(WINDCODE_ As Variant, TRADEDATE_ As Variant, TYPE_ As Integer) As Variant
    hks_info_industry_siccode = WindFunc("hks_info_industry_siccode", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(TRADEDATE_), TYPE_)
End Function

'Ó¦ÊÕÆ±¾Ý-ÉÌÒµ³Ð¶Ò»ãÆ± ,s_stmnote_nr_1
Function s_stmnote_nr_1(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_nr_1 = WindFunc("s_stmnote_nr_1", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_nr_1) <> vbString Then
      s_stmnote_nr_1 = s_stmnote_nr_1 / UnitVal_
    End If
End Function

'Ó¦ÊÕÆ±¾Ý-ÒøÐÐ³Ð¶Ò»ãÆ± ,s_stmnote_nr_2
Function s_stmnote_nr_2(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_nr_2 = WindFunc("s_stmnote_nr_2", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_nr_2) <> vbString Then
      s_stmnote_nr_2 = s_stmnote_nr_2 / UnitVal_
    End If
End Function

'Ó¦ÊÕÆ±¾Ý-ÆäËû ,s_stmnote_nr_3
Function s_stmnote_nr_3(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_nr_3 = WindFunc("s_stmnote_nr_3", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_nr_3) <> vbString Then
      s_stmnote_nr_3 = s_stmnote_nr_3 / UnitVal_
    End If
End Function

'Ó¦ÊÕÆ±¾Ý-ºÏ¼Æ ,s_stmnote_nr_total
Function s_stmnote_nr_total(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_nr_total = WindFunc("s_stmnote_nr_total", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_nr_total) <> vbString Then
      s_stmnote_nr_total = s_stmnote_nr_total / UnitVal_
    End If
End Function

' 2025/03/06
'»îÔ¾ÆÚÈ¨±êµÄ´úÂë ,w_active_op_undly
Function w_active_op_undly(WINDCODE_ As Variant, TRADEDATE_ As Variant, Exercisetype_ As String, TermType_ As String, Multipliertype As String) As Variant
    w_active_op_undly = WindFunc("w_active_op_undly", 5, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), Exercisetype_, TermType_, Multipliertype)
End Function

'ËùÊôWindÐÐÒµÃû³Æ(´©Í¸ÐÅÓÃÖ÷Ìå)(2024) ,b_issuer_actual_windindustry2024
Function b_issuer_actual_windindustry2024(WINDCODE_ As Variant, TYPE_ As Integer) As Variant
    b_issuer_actual_windindustry2024 = WindFunc("b_issuer_actual_windindustry2024", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), TYPE_)
End Function

' 2025/03/12
'ÊÇ·ñËùÊôÕ®È¯¸ÅÄî°å¿é ,b_info_bondconsector
Function b_info_bondconsector(WINDCODE_ As Variant, SectorID_ As String) As Variant
    b_info_bondconsector = WindFunc("b_info_bondconsector", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), SectorID_)
End Function

' 2025/03/25
'·Ö³öÔÙ±£ÏÕºÏÍ¬×Ê²ú ,s_stm07_bs_crcassets
Function s_stm07_bs_crcassets(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stm07_bs_crcassets = WindFunc("s_stm07_bs_crcassets", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stm07_bs_crcassets) <> vbString Then
      s_stm07_bs_crcassets = s_stm07_bs_crcassets / UnitVal_
    End If
End Function

'·Ö³öÔÙ±£ÏÕºÏÍ¬¸ºÕ® ,s_stm07_bs_crcliab
Function s_stm07_bs_crcliab(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stm07_bs_crcliab = WindFunc("s_stm07_bs_crcliab", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stm07_bs_crcliab) <> vbString Then
      s_stm07_bs_crcliab = s_stm07_bs_crcliab / UnitVal_
    End If
End Function

'±£ÏÕ·þÎñ·ÑÓÃ ,s_stm07_is_inssvccosts
Function s_stm07_is_inssvccosts(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stm07_is_inssvccosts = WindFunc("s_stm07_is_inssvccosts", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stm07_is_inssvccosts) <> vbString Then
      s_stm07_is_inssvccosts = s_stm07_is_inssvccosts / UnitVal_
    End If
End Function

'·Ö³ö±£·ÑµÄ·ÖÌ¯ ,s_stm07_is_apportcedprem
Function s_stm07_is_apportcedprem(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stm07_is_apportcedprem = WindFunc("s_stm07_is_apportcedprem", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stm07_is_apportcedprem) <> vbString Then
      s_stm07_is_apportcedprem = s_stm07_is_apportcedprem / UnitVal_
    End If
End Function

'Ì¯»Ø±£ÏÕ·þÎñ·ÑÓÃ ,s_stm07_is_amortinssvcco
Function s_stm07_is_amortinssvcco(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stm07_is_amortinssvcco = WindFunc("s_stm07_is_amortinssvcco", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stm07_is_amortinssvcco) <> vbString Then
      s_stm07_is_amortinssvcco = s_stm07_is_amortinssvcco / UnitVal_
    End If
End Function

'³Ð±£²ÆÎñËðÊ§ ,s_stm07_is_uwfinloss
Function s_stm07_is_uwfinloss(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stm07_is_uwfinloss = WindFunc("s_stm07_is_uwfinloss", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stm07_is_uwfinloss) <> vbString Then
      s_stm07_is_uwfinloss = s_stm07_is_uwfinloss / UnitVal_
    End If
End Function

'·Ö³öÔÙ±£ÏÕ²ÆÎñËðÒæ ,s_stm07_is_cedreinsfingl
Function s_stm07_is_cedreinsfingl(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stm07_is_cedreinsfingl = WindFunc("s_stm07_is_cedreinsfingl", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stm07_is_cedreinsfingl) <> vbString Then
      s_stm07_is_cedreinsfingl = s_stm07_is_cedreinsfingl / UnitVal_
    End If
End Function

'ÊÕµ½Ç©·¢±£ÏÕºÏÍ¬±£·ÑÈ¡µÃµÄÏÖ½ð ,s_stm07_cs_cashrecprem
Function s_stm07_cs_cashrecprem(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stm07_cs_cashrecprem = WindFunc("s_stm07_cs_cashrecprem", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stm07_cs_cashrecprem) <> vbString Then
      s_stm07_cs_cashrecprem = s_stm07_cs_cashrecprem / UnitVal_
    End If
End Function

'ÊÕµ½·ÖÈëÔÙ±£ÏÕºÏÍ¬µÄÏÖ½ð¾»¶î ,s_stm07_cs_ntcashrecced
Function s_stm07_cs_ntcashrecced(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stm07_cs_ntcashrecced = WindFunc("s_stm07_cs_ntcashrecced", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stm07_cs_ntcashrecced) <> vbString Then
      s_stm07_cs_ntcashrecced = s_stm07_cs_ntcashrecced / UnitVal_
    End If
End Function

'Ö§¸¶Ç©·¢±£ÏÕºÏÍ¬Åâ¿îµÄÏÖ½ð ,s_stm07_cs_cashpaidclaim
Function s_stm07_cs_cashpaidclaim(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stm07_cs_cashpaidclaim = WindFunc("s_stm07_cs_cashpaidclaim", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stm07_cs_cashpaidclaim) <> vbString Then
      s_stm07_cs_cashpaidclaim = s_stm07_cs_cashpaidclaim / UnitVal_
    End If
End Function

'Ö§¸¶·Ö³öÔÙ±£ÏÕºÏÍ¬µÄÏÖ½ð¾»¶î ,s_stm07_cs_ntcashpaidcrc
Function s_stm07_cs_ntcashpaidcrc(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stm07_cs_ntcashpaidcrc = WindFunc("s_stm07_cs_ntcashpaidcrc", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stm07_cs_ntcashpaidcrc) <> vbString Then
      s_stm07_cs_ntcashpaidcrc = s_stm07_cs_ntcashpaidcrc / UnitVal_
    End If
End Function

'±£µ¥ÖÊÑº´û¿î¾»Ôö¼Ó¶î ,s_stm07_cs_ntincloanpled
Function s_stm07_cs_ntincloanpled(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stm07_cs_ntincloanpled = WindFunc("s_stm07_cs_ntincloanpled", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stm07_cs_ntincloanpled) <> vbString Then
      s_stm07_cs_ntincloanpled = s_stm07_cs_ntincloanpled / UnitVal_
    End If
End Function

'µ¥¼¾¶È.±£ÏÕ·þÎñ·ÑÓÃ ,s_qstm07_is_inssvccosts
Function s_qstm07_is_inssvccosts(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_qstm07_is_inssvccosts = WindFunc("s_qstm07_is_inssvccosts", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_qstm07_is_inssvccosts) <> vbString Then
      s_qstm07_is_inssvccosts = s_qstm07_is_inssvccosts / UnitVal_
    End If
End Function

'µ¥¼¾¶È.·Ö³ö±£·ÑµÄ·ÖÌ¯ ,s_qstm07_is_apportcedprem
Function s_qstm07_is_apportcedprem(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_qstm07_is_apportcedprem = WindFunc("s_qstm07_is_apportcedprem", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_qstm07_is_apportcedprem) <> vbString Then
      s_qstm07_is_apportcedprem = s_qstm07_is_apportcedprem / UnitVal_
    End If
End Function

'µ¥¼¾¶È.Ì¯»Ø±£ÏÕ·þÎñ·ÑÓÃ ,s_qstm07_is_amortinssvcco
Function s_qstm07_is_amortinssvcco(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_qstm07_is_amortinssvcco = WindFunc("s_qstm07_is_amortinssvcco", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_qstm07_is_amortinssvcco) <> vbString Then
      s_qstm07_is_amortinssvcco = s_qstm07_is_amortinssvcco / UnitVal_
    End If
End Function

'µ¥¼¾¶È.³Ð±£²ÆÎñËðÊ§ ,s_qstm07_is_uwfinloss
Function s_qstm07_is_uwfinloss(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_qstm07_is_uwfinloss = WindFunc("s_qstm07_is_uwfinloss", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_qstm07_is_uwfinloss) <> vbString Then
      s_qstm07_is_uwfinloss = s_qstm07_is_uwfinloss / UnitVal_
    End If
End Function

'µ¥¼¾¶È.·Ö³öÔÙ±£ÏÕ²ÆÎñËðÒæ ,s_qstm07_is_cedreinsfingl
Function s_qstm07_is_cedreinsfingl(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_qstm07_is_cedreinsfingl = WindFunc("s_qstm07_is_cedreinsfingl", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_qstm07_is_cedreinsfingl) <> vbString Then
      s_qstm07_is_cedreinsfingl = s_qstm07_is_cedreinsfingl / UnitVal_
    End If
End Function

'µ¥¼¾¶È.ÊÕµ½Ç©·¢±£ÏÕºÏÍ¬±£·ÑÈ¡µÃµÄÏÖ½ð ,s_qstm07_cs_cashrecprem
Function s_qstm07_cs_cashrecprem(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_qstm07_cs_cashrecprem = WindFunc("s_qstm07_cs_cashrecprem", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_qstm07_cs_cashrecprem) <> vbString Then
      s_qstm07_cs_cashrecprem = s_qstm07_cs_cashrecprem / UnitVal_
    End If
End Function

'µ¥¼¾¶È.ÊÕµ½·ÖÈëÔÙ±£ÏÕºÏÍ¬µÄÏÖ½ð¾»¶î ,s_qstm07_cs_ntcashrecced
Function s_qstm07_cs_ntcashrecced(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_qstm07_cs_ntcashrecced = WindFunc("s_qstm07_cs_ntcashrecced", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_qstm07_cs_ntcashrecced) <> vbString Then
      s_qstm07_cs_ntcashrecced = s_qstm07_cs_ntcashrecced / UnitVal_
    End If
End Function

'µ¥¼¾¶È.Ö§¸¶Ç©·¢±£ÏÕºÏÍ¬Åâ¿îµÄÏÖ½ð ,s_qstm07_cs_cashpaidclaim
Function s_qstm07_cs_cashpaidclaim(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_qstm07_cs_cashpaidclaim = WindFunc("s_qstm07_cs_cashpaidclaim", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_qstm07_cs_cashpaidclaim) <> vbString Then
      s_qstm07_cs_cashpaidclaim = s_qstm07_cs_cashpaidclaim / UnitVal_
    End If
End Function

'µ¥¼¾¶È.Ö§¸¶·Ö³öÔÙ±£ÏÕºÏÍ¬µÄÏÖ½ð¾»¶î ,s_qstm07_cs_ntcashpaidcrc
Function s_qstm07_cs_ntcashpaidcrc(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_qstm07_cs_ntcashpaidcrc = WindFunc("s_qstm07_cs_ntcashpaidcrc", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_qstm07_cs_ntcashpaidcrc) <> vbString Then
      s_qstm07_cs_ntcashpaidcrc = s_qstm07_cs_ntcashpaidcrc / UnitVal_
    End If
End Function

'µ¥¼¾¶È.±£µ¥ÖÊÑº´û¿î¾»Ôö¼Ó¶î ,s_qstm07_cs_ntincloanpled
Function s_qstm07_cs_ntincloanpled(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_qstm07_cs_ntincloanpled = WindFunc("s_qstm07_cs_ntincloanpled", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_qstm07_cs_ntincloanpled) <> vbString Then
      s_qstm07_cs_ntincloanpled = s_qstm07_cs_ntincloanpled / UnitVal_
    End If
End Function

'Ç°Ê®´óÁ÷Í¨¹É¶«³Ö¹ÉÊýÁ¿»·±È ,s_holder_top10q_qoq
Function s_holder_top10q_qoq(WINDCODE_ As Variant, REPORTDATE_ As Variant) As Variant
    s_holder_top10q_qoq = WindFunc("s_holder_top10q_qoq", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_))
End Function

'ÖØ²ÖÐÐÒµÊÐÖµÕ¼¹ÉÆ±Í¶×ÊÊÐÖµ±È(ÉêÍò2021) ,f_prt_topsectortostock_sw2021
Function f_prt_topsectortostock_sw2021(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN As Byte) As Variant
    f_prt_topsectortostock_sw2021 = WindFunc("f_prt_topsectortostock_sw2021", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_), TopN)
End Function

'ÀúÊ·VaR ,f_risk_hvar
Function f_risk_hvar(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, Optional Cycle_ As Integer = 2, Optional ConfidenceLevel_ As Double = 0.95, Optional CalcType_ As Integer = 1) As Variant
    f_risk_hvar = WindFunc("f_risk_hvar", 5, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(StartDate_), GetValidDate(EndDate_), Cycle_, ConfidenceLevel_, CalcType_)
End Function

'µØ·½Õþ¸®Õ®ÊÐÖµ ,f_prt_localgov
Function f_prt_localgov(WINDCODE_ As Variant, REPORTDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    f_prt_localgov = WindFunc("f_prt_localgov", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_))
    If VarType(f_prt_localgov) <> vbString Then
      f_prt_localgov = f_prt_localgov / UnitVal_
    End If
End Function

'µØ·½Õþ¸®Õ®ÊÐÖµÕ¼»ù½ð×Ê²ú¾»Öµ±È ,f_prt_localgovtonav
Function f_prt_localgovtonav(WINDCODE_ As Variant, REPORTDATE_ As Variant) As Variant
    f_prt_localgovtonav = WindFunc("f_prt_localgovtonav", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_))
End Function

'µØ·½Õþ¸®Õ®ÊÐÖµÕ¼Õ®È¯Í¶×Ê¾»Öµ±È ,f_prt_localgovtobond
Function f_prt_localgovtobond(WINDCODE_ As Variant, REPORTDATE_ As Variant) As Variant
    f_prt_localgovtobond = WindFunc("f_prt_localgovtobond", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_))
End Function

'µØ·½Õþ¸®Õ®ÊÐÖµÕ¼»ù½ð×Ê²ú×ÜÖµ±È ,f_prt_localgovtoasset
Function f_prt_localgovtoasset(WINDCODE_ As Variant, REPORTDATE_ As Variant) As Variant
    f_prt_localgovtoasset = WindFunc("f_prt_localgovtoasset", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_))
End Function

'ÖÐÆÚÆ±¾ÝÕ¼»ù½ð×Ê²ú×ÜÖµ±È ,f_prt_mtntoasset
Function f_prt_mtntoasset(WINDCODE_ As Variant, REPORTDATE_ As Variant) As Variant
    f_prt_mtntoasset = WindFunc("f_prt_mtntoasset", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_))
End Function

'×îÐÂÐÐÈ¨¹«¸æÈÕ ,cb_clause_exannoundate
Function cb_clause_exannoundate(WINDCODE_ As Variant, DEALDATE_ As Variant, Optional TYPE_ As String = "C") As Variant
    cb_clause_exannoundate = WindFunc("cb_clause_exannoundate", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(DEALDATE_), TYPE_)
End Function

'¹ó½ðÊôÏÖ»õÌØÊâÊ±µã¼Û ,fut_dq_price_premetals
Function fut_dq_price_premetals(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    fut_dq_price_premetals = WindFunc("fut_dq_price_premetals", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_))
End Function

'Å®ÐÔÔ±¹¤ÈËÊý ,s_employee_f
Function s_employee_f(WINDCODE_ As Variant, TRADEDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    s_employee_f = WindFunc("s_employee_f", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_))
    If VarType(s_employee_f) <> vbString Then
      s_employee_f = s_employee_f / UnitVal_
    End If
End Function

'ÄÐÐÔÔ±¹¤ÈËÊý ,s_employee_m
Function s_employee_m(WINDCODE_ As Variant, TRADEDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    s_employee_m = WindFunc("s_employee_m", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_))
    If VarType(s_employee_m) <> vbString Then
      s_employee_m = s_employee_m / UnitVal_
    End If
End Function

'²îÂÃ·Ñ(ÏúÊÛ·ÑÓÃ) ,s_stmnote_others_7647
Function s_stmnote_others_7647(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_others_7647 = WindFunc("s_stmnote_others_7647", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_others_7647) <> vbString Then
      s_stmnote_others_7647 = s_stmnote_others_7647 / UnitVal_
    End If
End Function

'ÒµÎñÕÐ´ý·Ñ(ÏúÊÛ·ÑÓÃ) ,s_stmnote_others_7648
Function s_stmnote_others_7648(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_others_7648 = WindFunc("s_stmnote_others_7648", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_others_7648) <> vbString Then
      s_stmnote_others_7648 = s_stmnote_others_7648 / UnitVal_
    End If
End Function
'2025/03/31
'³õÊ¼·¢ÐÐ·ÑÓÃ ,s_ipo_initialexpense
Function s_ipo_initialexpense(WINDCODE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    s_ipo_initialexpense = WindFunc("s_ipo_initialexpense", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"))
    If VarType(s_ipo_initialexpense) <> vbString Then
      s_ipo_initialexpense = s_ipo_initialexpense / UnitVal_
    End If
End Function

'·¢ÐÐÊÐ¾»ÂÊ(³¬¶îÅäÊÛÇ°) ,s_ipo_pb_overallotbf
Function s_ipo_pb_overallotbf(WINDCODE_ As Variant) As Variant
    s_ipo_pb_overallotbf = WindFunc("s_ipo_pb_overallotbf", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"))
End Function

'ÍøÉÏ·¢ÐÐ»ñÅä»§Êý ,s_ipo_nooa
Function s_ipo_nooa(WINDCODE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    s_ipo_nooa = WindFunc("s_ipo_nooa", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"))
    If VarType(s_ipo_nooa) <> vbString Then
      s_ipo_nooa = s_ipo_nooa / UnitVal_
    End If
End Function

'Ê×·¢»ùÊ¯Í¶×ÊÕß³Ö¹ÉÊýÁ¿ºÏ¼Æ ,hks_ipo_tquacs
Function hks_ipo_tquacs(WINDCODE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    hks_ipo_tquacs = WindFunc("hks_ipo_tquacs", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"))
    If VarType(hks_ipo_tquacs) <> vbString Then
      hks_ipo_tquacs = hks_ipo_tquacs / UnitVal_
    End If
End Function

'Ê×·¢»ùÊ¯Í¶×ÊÕß³Ö¹É±ÈÀýºÏ¼Æ ,hks_ipo_tpctcs
Function hks_ipo_tpctcs(WINDCODE_ As Variant) As Variant
    hks_ipo_tpctcs = WindFunc("hks_ipo_tpctcs", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"))
End Function

'Ö¤È¯×îÖÕÐÞÕý¾ÃÆÚ ,b_abs_finaladjdur
Function b_abs_finaladjdur(WINDCODE_ As Variant) As Variant
    b_abs_finaladjdur = WindFunc("b_abs_finaladjdur", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"))
End Function

'·¢ÐÐ·Ö²ãÕ¼±È ,b_abs_issueprop
Function b_abs_issueprop(WINDCODE_ As Variant, DEALDATE_ As Variant) As Variant
    b_abs_issueprop = WindFunc("b_abs_issueprop", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_))
End Function

'ËùÊôÐÐÕþÇø»®(´©Í¸ÐÅÓÃÖ÷Ìå) ,b_issuer_actual_admin
Function b_issuer_actual_admin(WINDCODE_ As Variant, DivisionType_ As Integer, DEALDATE_ As Variant) As Variant
    b_issuer_actual_admin = WindFunc("b_issuer_actual_admin", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), DivisionType_, GetValidDate(DEALDATE_))
End Function

'Ô¤¸æ¹éÊôÓÚÄ¸¹«Ë¾ËùÓÐÕßÈ¨ÒæÉÏÏÞ ,s_profitnotice_oemax
Function s_profitnotice_oemax(WINDCODE_ As Variant, REPORTDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    s_profitnotice_oemax = WindFunc("s_profitnotice_oemax", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_))
    If VarType(s_profitnotice_oemax) <> vbString Then
      s_profitnotice_oemax = s_profitnotice_oemax / UnitVal_
    End If
End Function

'Ô¤¸æ¹éÊôÓÚÄ¸¹«Ë¾ËùÓÐÕßÈ¨ÒæÏÂÏÞ ,s_profitnotice_oemin
Function s_profitnotice_oemin(WINDCODE_ As Variant, REPORTDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    s_profitnotice_oemin = WindFunc("s_profitnotice_oemin", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_))
    If VarType(s_profitnotice_oemin) <> vbString Then
      s_profitnotice_oemin = s_profitnotice_oemin / UnitVal_
    End If
End Function

'ÉÏÄêÍ¬ÆÚ¹éÊôÓÚÄ¸¹«Ë¾ËùÓÐÕßÈ¨Òæ ,s_profitnotice_lastoe
Function s_profitnotice_lastoe(WINDCODE_ As Variant, REPORTDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    s_profitnotice_lastoe = WindFunc("s_profitnotice_lastoe", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_))
    If VarType(s_profitnotice_lastoe) <> vbString Then
      s_profitnotice_lastoe = s_profitnotice_lastoe / UnitVal_
    End If
End Function
' 2025/04/01
'Ç°ÊÕÅÌ¼Û(¿É¸´È¨) ,b_dq_adjpreclose
Function b_dq_adjpreclose(WINDCODE_ As Variant, TRADEDATE_ As Variant, PriceType_ As Byte, AdjustType_ As Byte) As Variant
    b_dq_adjpreclose = WindFunc("b_dq_adjpreclose", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(TRADEDATE_), PriceType_, AdjustType_)
End Function

'¿ªÅÌ¼Û(¿É¸´È¨) ,b_dq_adjopen
Function b_dq_adjopen(WINDCODE_ As Variant, TRADEDATE_ As Variant, PriceType_ As Byte, AdjustType_ As Byte) As Variant
    b_dq_adjopen = WindFunc("b_dq_adjopen", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(TRADEDATE_), PriceType_, AdjustType_)
End Function

'×î¸ß¼Û(¿É¸´È¨) ,b_dq_adjhigh
Function b_dq_adjhigh(WINDCODE_ As Variant, TRADEDATE_ As Variant, PriceType_ As Byte, AdjustType_ As Byte) As Variant
    b_dq_adjhigh = WindFunc("b_dq_adjhigh", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(TRADEDATE_), PriceType_, AdjustType_)
End Function

'×îµÍ¼Û(¿É¸´È¨) ,b_dq_adjlow
Function b_dq_adjlow(WINDCODE_ As Variant, TRADEDATE_ As Variant, PriceType_ As Byte, AdjustType_ As Byte) As Variant
    b_dq_adjlow = WindFunc("b_dq_adjlow", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(TRADEDATE_), PriceType_, AdjustType_)
End Function

'ÊÕÅÌ¼Û(¿É¸´È¨) ,b_dq_adjclose
Function b_dq_adjclose(WINDCODE_ As Variant, TRADEDATE_ As Variant, PriceType_ As Byte, AdjustType_ As Byte) As Variant
    b_dq_adjclose = WindFunc("b_dq_adjclose", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(TRADEDATE_), PriceType_, AdjustType_)
End Function

'¸´È¨Òò×Ó ,b_dq_adjfactor
Function b_dq_adjfactor(WINDCODE_ As Variant, TRADEDATE_ As Variant, PriceType_ As Byte) As Variant
    b_dq_adjfactor = WindFunc("b_dq_adjfactor", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(TRADEDATE_), PriceType_)
End Function

'Çø¼äÇ°ÊÕÅÌ¼Û(¿É¸´È¨) ,b_pq_adjpreclose
Function b_pq_adjpreclose(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, PriceType_ As Byte, AdjustType_ As Byte) As Variant
    b_pq_adjpreclose = WindFunc("b_pq_adjpreclose", 5, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(StartDate_), GetValidDate(EndDate_), PriceType_, AdjustType_)
End Function

'Çø¼ä¿ªÅÌ¼Û(¿É¸´È¨) ,b_pq_adjopen
Function b_pq_adjopen(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, PriceType_ As Byte, AdjustType_ As Byte) As Variant
    b_pq_adjopen = WindFunc("b_pq_adjopen", 5, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(StartDate_), GetValidDate(EndDate_), PriceType_, AdjustType_)
End Function

'Çø¼ä×î¸ß¼Û(¿É¸´È¨) ,b_pq_adjhigh
Function b_pq_adjhigh(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, PriceType_ As Byte, AdjustType_ As Byte) As Variant
    b_pq_adjhigh = WindFunc("b_pq_adjhigh", 5, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(StartDate_), GetValidDate(EndDate_), PriceType_, AdjustType_)
End Function

'Çø¼ä×îµÍ¼Û(¿É¸´È¨) ,b_pq_adjlow
Function b_pq_adjlow(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, PriceType_ As Byte, AdjustType_ As Byte) As Variant
    b_pq_adjlow = WindFunc("b_pq_adjlow", 5, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(StartDate_), GetValidDate(EndDate_), PriceType_, AdjustType_)
End Function

'Çø¼äÊÕÅÌ¼Û(¿É¸´È¨) ,b_pq_adjclose
Function b_pq_adjclose(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, PriceType_ As Byte, AdjustType_ As Byte) As Variant
    b_pq_adjclose = WindFunc("b_pq_adjclose", 5, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(StartDate_), GetValidDate(EndDate_), PriceType_, AdjustType_)
End Function

'Çø¼ä×î¸ßÊÕÅÌ¼Û(¿É¸´È¨) ,b_pq_adjhighclose
Function b_pq_adjhighclose(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, PriceType_ As Byte, AdjustType_ As Byte) As Variant
    b_pq_adjhighclose = WindFunc("b_pq_adjhighclose", 5, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(StartDate_), GetValidDate(EndDate_), PriceType_, AdjustType_)
End Function

'Çø¼ä×îµÍÊÕÅÌ¼Û(¿É¸´È¨) ,b_pq_adjlowclose
Function b_pq_adjlowclose(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, PriceType_ As Byte, AdjustType_ As Byte) As Variant
    b_pq_adjlowclose = WindFunc("b_pq_adjlowclose", 5, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(StartDate_), GetValidDate(EndDate_), PriceType_, AdjustType_)
End Function

'»ØÊÛ´¥·¢½ø¶È ,cb_anal_puttrigprog
Function cb_anal_puttrigprog(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    cb_anal_puttrigprog = WindFunc("cb_anal_puttrigprog", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_))
End Function

'µ¥¼¾¶È.³ýË°ºóÀûÈó ,hks_qstm_is_60
Function hks_qstm_is_60(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, CURTYPE_ As String, Optional UnitVal_ As Double = 1) As Variant
    hks_qstm_is_60 = WindFunc("hks_qstm_is_60", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(REPORTDATE_), TYPE_, GetValidCurType(CURTYPE_))
    If VarType(hks_qstm_is_60) <> vbString Then
      hks_qstm_is_60 = hks_qstm_is_60 / UnitVal_
    End If
End Function

'»ØÊÛ½ø¶È±ÈÀý ,cb_anal_puttrigratio
Function cb_anal_puttrigratio(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    cb_anal_puttrigratio = WindFunc("cb_anal_puttrigratio", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_))
End Function

'»ØÊÛ´¥·¢Çé¿ö ,cb_anal_puttrigsit
Function cb_anal_puttrigsit(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    cb_anal_puttrigsit = WindFunc("cb_anal_puttrigsit", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_))
End Function

'»ØÊÛ´¥·¢ÈÕÆÚ ,cb_anal_puttrigdate
Function cb_anal_puttrigdate(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    cb_anal_puttrigdate = WindFunc("cb_anal_puttrigdate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_))
End Function

'»ØÊÛÉê±¨ÆÚ ,cb_anal_putdecperiod
Function cb_anal_putdecperiod(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    cb_anal_putdecperiod = WindFunc("cb_anal_putdecperiod", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_))
End Function

'ÏÂÒ»»ØÊÛÌõ¼þÆðÊ¼ÈÕ ,cb_anal_putnxtdate
Function cb_anal_putnxtdate(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    cb_anal_putnxtdate = WindFunc("cb_anal_putnxtdate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_))
End Function

'Êê»Ø´¥·¢½ø¶È ,cb_anal_caclltrigprog
Function cb_anal_caclltrigprog(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    cb_anal_caclltrigprog = WindFunc("cb_anal_caclltrigprog", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_))
End Function

'Êê»Ø½ø¶È±ÈÀý ,cb_anal_caclltrigratio
Function cb_anal_caclltrigratio(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    cb_anal_caclltrigratio = WindFunc("cb_anal_caclltrigratio", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_))
End Function

'Êê»Ø´¥·¢Çé¿ö ,cb_anal_caclltrigsit
Function cb_anal_caclltrigsit(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    cb_anal_caclltrigsit = WindFunc("cb_anal_caclltrigsit", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_))
End Function

'Ô¤¼ÆÊê»Ø´¥·¢ÌáÊ¾ÈÕ ,cb_anal_caclldatehint
Function cb_anal_caclldatehint(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    cb_anal_caclldatehint = WindFunc("cb_anal_caclldatehint", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_))
End Function

'Êê»Ø´¥·¢ÈÕÆÚ ,cb_anal_caclltrigdate
Function cb_anal_caclltrigdate(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    cb_anal_caclltrigdate = WindFunc("cb_anal_caclltrigdate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_))
End Function

'ÏÂÒ»Êê»ØÌõ¼þÆðÊ¼ÈÕ ,cb_anal_cacllnxtdate
Function cb_anal_cacllnxtdate(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    cb_anal_cacllnxtdate = WindFunc("cb_anal_cacllnxtdate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_))
End Function

'ÏÂÐÞ´¥·¢½ø¶È ,cb_anal_resettrigprog
Function cb_anal_resettrigprog(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    cb_anal_resettrigprog = WindFunc("cb_anal_resettrigprog", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_))
End Function

'ÏÂÐÞ½ø¶È±ÈÀý ,cb_anal_resettrigratio
Function cb_anal_resettrigratio(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    cb_anal_resettrigratio = WindFunc("cb_anal_resettrigratio", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_))
End Function

'ÏÂÐÞ´¥·¢Çé¿ö ,cb_anal_resettrigsit
Function cb_anal_resettrigsit(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    cb_anal_resettrigsit = WindFunc("cb_anal_resettrigsit", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_))
End Function

'Ô¤¼ÆÏÂÐÞ´¥·¢ÌáÊ¾ÈÕ ,cb_anal_resetdatehint
Function cb_anal_resetdatehint(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    cb_anal_resetdatehint = WindFunc("cb_anal_resetdatehint", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_))
End Function

'ÏÂÐÞ´¥·¢ÈÕÆÚ ,cb_anal_resettrigdate
Function cb_anal_resettrigdate(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    cb_anal_resettrigdate = WindFunc("cb_anal_resettrigdate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_))
End Function

'×ª¹É¼ÛÐÞÕý¹«¸æÈÕ ,cb_anal_resetpubdate
Function cb_anal_resetpubdate(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    cb_anal_resetpubdate = WindFunc("cb_anal_resetpubdate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_))
End Function

'×ª¹É¼ÛÐÞÕýÈÕ ,cb_anal_resetdate
Function cb_anal_resetdate(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    cb_anal_resetdate = WindFunc("cb_anal_resetdate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_))
End Function

'×ª¹É¼Û²»ÐÞÕý¹«¸æÈÕ ,cb_anal_noresetpubdate
Function cb_anal_noresetpubdate(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    cb_anal_noresetpubdate = WindFunc("cb_anal_noresetpubdate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_))
End Function

'ÏÂÒ»×ª¹É¼ÛÐÞÕýÆðÊ¼ÈÕ ,cb_anal_resetnxtdate
Function cb_anal_resetnxtdate(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    cb_anal_resetnxtdate = WindFunc("cb_anal_resetnxtdate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "C"), GetValidDate(TRADEDATE_))
End Function

'2025/04/09
'Ñ­»·ÆÚ½ØÖ¹ÈÕ ,b_abs_reinvestenddate
Function b_abs_reinvestenddate(WINDCODE_ As Variant) As Variant
    b_abs_reinvestenddate = WindFunc("b_abs_reinvestenddate", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"))
End Function

'ÊÐÓ¯ÂÊPE(TTM,ÌÞ³ý¸ºÖµ)·ÖÎ»Êý ,i_val_penonngtv_percentile
Function i_val_penonngtv_percentile(WINDCODE_ As Variant, TRADEDATE_ As Variant, StartDate_ As Variant, EndDate_ As Variant) As Variant
    i_val_penonngtv_percentile = WindFunc("i_val_penonngtv_percentile", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "I"), GetValidDate(TRADEDATE_), GetValidDate(StartDate_), GetValidDate(EndDate_))
End Function

'Ó¦ÊÕÕË¿î-½ð¶î(°´ÐÔÖÊ) ,s_stmnote_aramount_cat
Function s_stmnote_aramount_cat(WINDCODE_ As Variant, REPORTDATE_ As Variant, Category_ As Integer, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_aramount_cat = WindFunc("s_stmnote_aramount_cat", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), Category_)
    If VarType(s_stmnote_aramount_cat) <> vbString Then
      s_stmnote_aramount_cat = s_stmnote_aramount_cat / UnitVal_
    End If
End Function

'Ó¦ÊÕÕË¿î-±ÈÀý(°´ÐÔÖÊ) ,s_stmnote_arratio_cat
Function s_stmnote_arratio_cat(WINDCODE_ As Variant, REPORTDATE_ As Variant, Category_ As Integer) As Variant
    s_stmnote_arratio_cat = WindFunc("s_stmnote_arratio_cat", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), Category_)
End Function

'Äê³õÖÁ½ñÕÇµø·ù ,s_ytd_pctchange
Function s_ytd_pctchange(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    s_ytd_pctchange = WindFunc("s_ytd_pctchange", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_))
End Function

'µ½ÆÚÈÕÆÚ ,b_info_maturitdate
Function b_info_maturitdate(WINDCODE_ As Variant) As Variant
    b_info_maturitdate = WindFunc("b_info_maturitdate", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"))
End Function

' 2025/04/14
'±£ÏÕ×Ê¹Üµ÷ÑÐ´ÎÊý ,s_ir_nosoinam
Function s_ir_nosoinam(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant) As Variant
    s_ir_nosoinam = WindFunc("s_ir_nosoinam", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(StartDate_), GetValidDate(EndDate_))
End Function

'±£ÏÕ×Ê¹Üµ÷ÑÐ¼ÒÊý ,s_ir_noinami
Function s_ir_noinami(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant) As Variant
    s_ir_noinami = WindFunc("s_ir_noinami", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(StartDate_), GetValidDate(EndDate_))
End Function

'µ÷ÑÐ×î¶àµÄ±£ÏÕ×Ê¹Ü ,s_ir_tmrinam
Function s_ir_tmrinam(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant) As Variant
    s_ir_tmrinam = WindFunc("s_ir_tmrinam", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(StartDate_), GetValidDate(EndDate_))
End Function

' 2025/04/15
'¹«Ë¾Ãû³ÆÌáÈ¡WindÕ®È¯´úÂë(Ê×Ö»Õ®È¯) ,corporatename_windbondcode_1st
Function corporatename_windbondcode_1st(CompanyName_ As String, BondType_ As Integer) As Variant
    corporatename_windbondcode_1st = WindFunc("corporatename_windbondcode_1st", 2, 1, CompanyName_, BondType_)
End Function

'³Áµí×Ê½ð ,fut_info_sunkcapital
Function fut_info_sunkcapital(WINDCODE_ As Variant, TRADEDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    fut_info_sunkcapital = WindFunc("fut_info_sunkcapital", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_))
    If VarType(fut_info_sunkcapital) <> vbString Then
      fut_info_sunkcapital = fut_info_sunkcapital / UnitVal_
    End If
End Function

'×Ê½ðÁ÷Ïò ,fut_info_capitalflow
Function fut_info_capitalflow(WINDCODE_ As Variant, TRADEDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    fut_info_capitalflow = WindFunc("fut_info_capitalflow", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_))
    If VarType(fut_info_capitalflow) <> vbString Then
      fut_info_capitalflow = fut_info_capitalflow / UnitVal_
    End If
End Function

'³Ö²Ö¶î±ä»¯ ,fut_dq_oiamount
Function fut_dq_oiamount(WINDCODE_ As Variant, TRADEDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    fut_dq_oiamount = WindFunc("fut_dq_oiamount", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_))
    If VarType(fut_dq_oiamount) <> vbString Then
      fut_dq_oiamount = fut_dq_oiamount / UnitVal_
    End If
End Function

'×¨ÏîÕ®ÓÃ×÷ÏîÄ¿×Ê±¾½ð ,b_info_useasprojcap
Function b_info_useasprojcap(WINDCODE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    b_info_useasprojcap = WindFunc("b_info_useasprojcap", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"))
    If VarType(b_info_useasprojcap) <> vbString Then
      b_info_useasprojcap = b_info_useasprojcap / UnitVal_
    End If
End Function

'×¨ÏîÏîÄ¿ÊýÁ¿ ,b_info_numspcproj
Function b_info_numspcproj(WINDCODE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    b_info_numspcproj = WindFunc("b_info_numspcproj", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"))
    If VarType(b_info_numspcproj) <> vbString Then
      b_info_numspcproj = b_info_numspcproj / UnitVal_
    End If
End Function

'×¨ÏîÕ®Í¶ÏòÁìÓòÒ»¼¶·ÖÀà ,b_info_sppboacfprcf
Function b_info_sppboacfprcf(WINDCODE_ As Variant) As Variant
    b_info_sppboacfprcf = WindFunc("b_info_sppboacfprcf", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"))
End Function

'×¨ÏîÕ®Í¶ÏòÁìÓò¶þ¼¶·ÖÀà ,b_info_sppboacfsccf
Function b_info_sppboacfsccf(WINDCODE_ As Variant) As Variant
    b_info_sppboacfsccf = WindFunc("b_info_sppboacfsccf", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"))
End Function

' 2025/04/16
'ÏÖ½ð¹ÉÏ¢³ýÈ¨ÈÕ ,hks_ev_Exdate
Function hks_ev_Exdate(WINDCODE_ As Variant, TRADEDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    hks_ev_Exdate = WindFunc("hks_ev_Exdate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(TRADEDATE_))
    If VarType(hks_ev_Exdate) <> vbString Then
      hks_ev_Exdate = hks_ev_Exdate / UnitVal_
    End If
End Function

'ÏÖ½ð¹ÉÏ¢ÅÉÏ¢ÈÕ ,hks_ev_PayDate
Function hks_ev_PayDate(WINDCODE_ As Variant, TRADEDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    hks_ev_PayDate = WindFunc("hks_ev_PayDate", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(TRADEDATE_))
    If VarType(hks_ev_PayDate) <> vbString Then
      hks_ev_PayDate = hks_ev_PayDate / UnitVal_
    End If
End Function

' 2024/04/30
'Wind ESGÆÀ¼¶ÈÕÆÚ ,s_esg_ratingdate_wind
Function s_esg_ratingdate_wind(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    s_esg_ratingdate_wind = WindFunc("s_esg_ratingdate_wind", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_))
End Function

'ÀÛ¼ÆÀ©Ä¼·¢ÊÛ½ð¶î ,f_reits_cumexpvalue
Function f_reits_cumexpvalue(WINDCODE_ As Variant, TRADEDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    f_reits_cumexpvalue = WindFunc("f_reits_cumexpvalue", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_))
    If VarType(f_reits_cumexpvalue) <> vbString Then
      f_reits_cumexpvalue = f_reits_cumexpvalue / UnitVal_
    End If
End Function

'ÀÛ¼ÆÀ©Ä¼·¢ÊÛ·Ý¶î ,f_reits_cumexpshare
Function f_reits_cumexpshare(WINDCODE_ As Variant, TRADEDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    f_reits_cumexpshare = WindFunc("f_reits_cumexpshare", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_))
    If VarType(f_reits_cumexpshare) <> vbString Then
      f_reits_cumexpshare = f_reits_cumexpshare / UnitVal_
    End If
End Function

'Çø¼ä×î¸ßÖ÷ÌåÆÀ¼¶ ,b_info_pq_highestcreditrating
Function b_info_pq_highestcreditrating(WINDCODE_ As Variant, StartDate_ As Variant, DATE_ As Variant, RATINGAGENCY_ As String) As Variant
    b_info_pq_highestcreditrating = WindFunc("b_info_pq_highestcreditrating", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(StartDate_), GetValidDate(DATE_), RATINGAGENCY_)
End Function

'Çø¼ä×îµÍÖ÷ÌåÆÀ¼¶ ,b_info_pq_lowestcreditrating
Function b_info_pq_lowestcreditrating(WINDCODE_ As Variant, StartDate_ As Variant, DATE_ As Variant, RATINGAGENCY_ As String) As Variant
    b_info_pq_lowestcreditrating = WindFunc("b_info_pq_lowestcreditrating", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(StartDate_), GetValidDate(DATE_), RATINGAGENCY_)
End Function

'ÊÇ·ñ×¨¾«ÌØÐÂÆóÒµ(Ö§³ÖÀúÊ·) ,s_info_zjtxornot1
Function s_info_zjtxornot1(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    s_info_zjtxornot1 = WindFunc("s_info_zjtxornot1", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_))
End Function

'ÊÇ·ñÆóÒµ±¾ÉíÎª×¨¾«ÌØÐÂ(Ö§³ÖÀúÊ·) ,s_info_zjtxitselfornot1
Function s_info_zjtxitselfornot1(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    s_info_zjtxitselfornot1 = WindFunc("s_info_zjtxitselfornot1", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_))
End Function

'ÊÇ·ñÆóÒµµÄ²Î¿Ø¹É¹«Ë¾Îª×¨¾«ÌØÐÂÆóÒµ(Ö§³ÖÀúÊ·) ,s_info_ckgzjtxornot1
Function s_info_ckgzjtxornot1(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    s_info_ckgzjtxornot1 = WindFunc("s_info_ckgzjtxornot1", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_))
End Function

'·¢Õ®Ö÷ÌåÀúÊ·ÐÅÓÃµÈ¼¶(Ö¸¶¨»ú¹¹) ,b_info_issuerhisrating
Function b_info_issuerhisrating(WINDCODE_ As Variant, RATINGAGENCY_ As String, DEALDATE_ As Variant, RatedCompanyType_ As Byte) As Variant
    b_info_issuerhisrating = WindFunc("b_info_issuerhisrating", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), RATINGAGENCY_, GetValidDate(DEALDATE_), RatedCompanyType_)
End Function

'¹ÜÀíÈËÔ±¹¤ÈÏ¹º·Ý¶î ,f_staff_sub_shares
Function f_staff_sub_shares(WINDCODE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    f_staff_sub_shares = WindFunc("f_staff_sub_shares", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"))
    If VarType(f_staff_sub_shares) <> vbString Then
      f_staff_sub_shares = f_staff_sub_shares / UnitVal_
    End If
End Function

'¹ÜÀíÈËÔ±¹¤ÈÏ¹º±ÈÀý ,f_staff_sub_ratio
Function f_staff_sub_ratio(WINDCODE_ As Variant) As Variant
    f_staff_sub_ratio = WindFunc("f_staff_sub_ratio", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"))
End Function

'¹ÜÀíÈËÈÏ¹º·Ý¶î ,f_mgmt_sub_shares
Function f_mgmt_sub_shares(WINDCODE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    f_mgmt_sub_shares = WindFunc("f_mgmt_sub_shares", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"))
    If VarType(f_mgmt_sub_shares) <> vbString Then
      f_mgmt_sub_shares = f_mgmt_sub_shares / UnitVal_
    End If
End Function

'¹ÜÀíÈËÈÏ¹º±ÈÀý ,f_mgmt_sub_ratio
Function f_mgmt_sub_ratio(WINDCODE_ As Variant) As Variant
    f_mgmt_sub_ratio = WindFunc("f_mgmt_sub_ratio", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"))
End Function

'Ö¤¼à»á½ÓÊÕ¾³Íâ·¢ÐÐ²ÄÁÏÈÕÆÚ ,hks_ipo_acpdt
Function hks_ipo_acpdt(WINDCODE_ As Variant) As Variant
    hks_ipo_acpdt = WindFunc("hks_ipo_acpdt", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"))
End Function

'Ö¤¼à»á¾³Íâ·¢ÐÐ±¸°¸ÈÕÆÚ ,hks_ipo_findt
Function hks_ipo_findt(WINDCODE_ As Variant) As Variant
    hks_ipo_findt = WindFunc("hks_ipo_findt", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"))
End Function

'ÌØÊâÊ£ÓàÆÚÏÞËµÃ÷(×î½üÐÐÈ¨ÈÕ) ,b_info_termnote2
Function b_info_termnote2(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    b_info_termnote2 = WindFunc("b_info_termnote2", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(TRADEDATE_))
End Function

'2025/05/07
'Ó¦½»Ë°·Ñ-»·¾³±£»¤Ë° ,s_stmnote_txpe
Function s_stmnote_txpe(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_txpe = WindFunc("s_stmnote_txpe", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_txpe) <> vbString Then
      s_stmnote_txpe = s_stmnote_txpe / UnitVal_
    End If
End Function

'ÊÖÐø·Ñ¼°Ó¶½ðÊÕÈë:Ö¤È¯¾­¼ÍÒµÎñ:´úÀíÂòÂôÖ¤È¯ÒµÎñ ,s_stmnote_sec_security
Function s_stmnote_sec_security(WINDCODE_ As Variant, REPORTDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_sec_security = WindFunc("s_stmnote_sec_security", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_))
    If VarType(s_stmnote_sec_security) <> vbString Then
      s_stmnote_sec_security = s_stmnote_sec_security / UnitVal_
    End If
End Function

'2025/05/09
'ÏÖ½ð·Öºì×Ü¶î ,hks_div_accmdivrpt
Function hks_div_accmdivrpt(WINDCODE_ As Variant, REPORTDATE_ As Variant, Optional CURTYPE_ As String, Optional UnitVal_ As Double = 1) As Variant
    hks_div_accmdivrpt = WindFunc("hks_div_accmdivrpt", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(REPORTDATE_), GetValidCurType(CURTYPE_))
    If VarType(hks_div_accmdivrpt) <> vbString Then
      hks_div_accmdivrpt = hks_div_accmdivrpt / UnitVal_
    End If
End Function

'±£ÏÕ·þÎñÊÕÈë ,s_stm07_is_inssvcincome
Function s_stm07_is_inssvcincome(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stm07_is_inssvcincome = WindFunc("s_stm07_is_inssvcincome", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stm07_is_inssvcincome) <> vbString Then
      s_stm07_is_inssvcincome = s_stm07_is_inssvcincome / UnitVal_
    End If
End Function

'µ¥¼¾¶È.±£ÏÕ·þÎñÊÕÈë ,s_qstm07_is_inssvcincome
Function s_qstm07_is_inssvcincome(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_qstm07_is_inssvcincome = WindFunc("s_qstm07_is_inssvcincome", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_qstm07_is_inssvcincome) <> vbString Then
      s_qstm07_is_inssvcincome = s_qstm07_is_inssvcincome / UnitVal_
    End If
End Function

' 2025/05/13
'ÖÜ³É½»¶î(±ÒÖÖ×ª»») ,hks_wq_amount
Function hks_wq_amount(WINDCODE_ As Variant, TRADEDATE_ As Variant, Optional CURTYPE_ As String, Optional UnitVal_ As Double = 1) As Variant
    hks_wq_amount = WindFunc("hks_wq_amount", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(TRADEDATE_), GetValidCurType(CURTYPE_))
    If VarType(hks_wq_amount) <> vbString Then
      hks_wq_amount = hks_wq_amount / UnitVal_
    End If
End Function

'ÔÂ³É½»¶î(±ÒÖÖ×ª»») ,hks_mq_amount
Function hks_mq_amount(WINDCODE_ As Variant, TRADEDATE_ As Variant, Optional CURTYPE_ As String, Optional UnitVal_ As Double = 1) As Variant
    hks_mq_amount = WindFunc("hks_mq_amount", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(TRADEDATE_), GetValidCurType(CURTYPE_))
    If VarType(hks_mq_amount) <> vbString Then
      hks_mq_amount = hks_mq_amount / UnitVal_
    End If
End Function

'Äê³É½»¶î(±ÒÖÖ×ª»») ,hks_yq_amount
Function hks_yq_amount(WINDCODE_ As Variant, TRADEDATE_ As Variant, Optional CURTYPE_ As String, Optional UnitVal_ As Double = 1) As Variant
    hks_yq_amount = WindFunc("hks_yq_amount", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(TRADEDATE_), GetValidCurType(CURTYPE_))
    If VarType(hks_yq_amount) <> vbString Then
      hks_yq_amount = hks_yq_amount / UnitVal_
    End If
End Function

'Çø¼äÈÕ¾ù³É½»¶î(±ÒÖÖ×ª»») ,hks_pq_avgamount1
Function hks_pq_avgamount1(WINDCODE_ As Variant, StartDate_ As Variant, DATE_ As Variant, Optional CURTYPE_ As String, Optional UnitVal_ As Double = 1) As Variant
    hks_pq_avgamount1 = WindFunc("hks_pq_avgamount1", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "H"), GetValidDate(StartDate_), GetValidDate(DATE_), GetValidCurType(CURTYPE_))
    If VarType(hks_pq_avgamount1) <> vbString Then
      hks_pq_avgamount1 = hks_pq_avgamount1 / UnitVal_
    End If
End Function

'·¢ÐÐÈËÊ×´Î·¢Õ®ÈÕ ,b_info_bissuingdate
Function b_info_bissuingdate(WINDCODE_ As Variant) As Variant
    b_info_bissuingdate = WindFunc("b_info_bissuingdate", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"))
End Function

'ÐÅÓÃ¼õÖµËðÊ§-ºÏ¼Æ ,s_stmnote_ciltotal
Function s_stmnote_ciltotal(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_ciltotal = WindFunc("s_stmnote_ciltotal", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_ciltotal) <> vbString Then
      s_stmnote_ciltotal = s_stmnote_ciltotal / UnitVal_
    End If
End Function

'Ó¦ÊÕÕË¿î¼õÖµËðÊ§ ,s_stmnote_cil_1
Function s_stmnote_cil_1(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_cil_1 = WindFunc("s_stmnote_cil_1", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_cil_1) <> vbString Then
      s_stmnote_cil_1 = s_stmnote_cil_1 / UnitVal_
    End If
End Function

'Ó¦ÊÕÆ±¾Ý¼õÖµËðÊ§ ,s_stmnote_cil_2
Function s_stmnote_cil_2(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_cil_2 = WindFunc("s_stmnote_cil_2", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_cil_2) <> vbString Then
      s_stmnote_cil_2 = s_stmnote_cil_2 / UnitVal_
    End If
End Function

'Õ®È¨Í¶×Ê¼õÖµËðÊ§ ,s_stmnote_cil_3
Function s_stmnote_cil_3(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_cil_3 = WindFunc("s_stmnote_cil_3", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_cil_3) <> vbString Then
      s_stmnote_cil_3 = s_stmnote_cil_3 / UnitVal_
    End If
End Function

'ÆäËûÕ®È¨Í¶×Ê¼õÖµËðÊ§ ,s_stmnote_cil_4
Function s_stmnote_cil_4(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_cil_4 = WindFunc("s_stmnote_cil_4", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_cil_4) <> vbString Then
      s_stmnote_cil_4 = s_stmnote_cil_4 / UnitVal_
    End If
End Function

'ÆäËûÓ¦ÊÕ¿î¼õÖµËðÊ§ ,s_stmnote_cil_5
Function s_stmnote_cil_5(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_cil_5 = WindFunc("s_stmnote_cil_5", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_cil_5) <> vbString Then
      s_stmnote_cil_5 = s_stmnote_cil_5 / UnitVal_
    End If
End Function

'³¤ÆÚÓ¦ÊÕ¿î¼õÖµËðÊ§ ,s_stmnote_cil_6
Function s_stmnote_cil_6(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_cil_6 = WindFunc("s_stmnote_cil_6", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_cil_6) <> vbString Then
      s_stmnote_cil_6 = s_stmnote_cil_6 / UnitVal_
    End If
End Function

'ÆÚ»õ¹«Ë¾»áÔ±ÆÚ»õ¿ª²ÖÏÞ¶î ,fut_info_oplimit_ftcom
Function fut_info_oplimit_ftcom(WINDCODE_ As Variant, TRADEDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    fut_info_oplimit_ftcom = WindFunc("fut_info_oplimit_ftcom", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_))
    If VarType(fut_info_oplimit_ftcom) <> vbString Then
      fut_info_oplimit_ftcom = fut_info_oplimit_ftcom / UnitVal_
    End If
End Function

'·ÇÆÚ»õ¹«Ë¾»áÔ±ÆÚ»õ¿ª²ÖÏÞ¶î ,fut_info_oplimit_nonft
Function fut_info_oplimit_nonft(WINDCODE_ As Variant, TRADEDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    fut_info_oplimit_nonft = WindFunc("fut_info_oplimit_nonft", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_))
    If VarType(fut_info_oplimit_nonft) <> vbString Then
      fut_info_oplimit_nonft = fut_info_oplimit_nonft / UnitVal_
    End If
End Function

'ÆÚ»õ¹«Ë¾¿Í»§ÆÚ»õ¿ª²ÖÏÞ¶î ,fut_info_oplimit_client
Function fut_info_oplimit_client(WINDCODE_ As Variant, TRADEDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    fut_info_oplimit_client = WindFunc("fut_info_oplimit_client", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_))
    If VarType(fut_info_oplimit_client) <> vbString Then
      fut_info_oplimit_client = fut_info_oplimit_client / UnitVal_
    End If
End Function

'Ö¤È¯È«³ÆÌáÈ¡Wind´úÂë ,fullname_windcode
Function fullname_windcode(FullName As String) As Variant
    fullname_windcode = WindFunc("fullname_windcode", 1, 1, FullName, Null, Null, Null, Null, Null)
End Function

'Êý¾Ý×ÊÔ´_ÕËÃæ¼ÛÖµ ,s_stmnote_dataresources
Function s_stmnote_dataresources(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_dataresources = WindFunc("s_stmnote_dataresources", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_dataresources) <> vbString Then
      s_stmnote_dataresources = s_stmnote_dataresources / UnitVal_
    End If
End Function

'2025/05/16
'ËùÊô¸ÅÄî°å¿é ,b_info_concept
Function b_info_concept(WINDCODE_ As Variant) As Variant
    b_info_concept = WindFunc("b_info_concept", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"))
End Function

'2025/05/21
'½ðÈÚ¹¤¾ß³ÖÓÐÆÚ¼äµÄÍ¶×ÊÊÕÒæ ,s_stmnote_invincome_17
Function s_stmnote_invincome_17(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_invincome_17 = WindFunc("s_stmnote_invincome_17", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_invincome_17) <> vbString Then
      s_stmnote_invincome_17 = s_stmnote_invincome_17 / UnitVal_
    End If
End Function

'Õ®È¨Í¶×ÊÔÚ³ÖÓÐÆÚ¼äµÄÍ¶×ÊÊÕÒæ ,s_stmnote_invincome_18
Function s_stmnote_invincome_18(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_invincome_18 = WindFunc("s_stmnote_invincome_18", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_invincome_18) <> vbString Then
      s_stmnote_invincome_18 = s_stmnote_invincome_18 / UnitVal_
    End If
End Function

'ÆäËûÕ®È¨Í¶×ÊÔÚ³ÖÓÐÆÚ¼äµÄÍ¶×ÊÊÕÒæ ,s_stmnote_invincome_19
Function s_stmnote_invincome_19(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_invincome_19 = WindFunc("s_stmnote_invincome_19", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_invincome_19) <> vbString Then
      s_stmnote_invincome_19 = s_stmnote_invincome_19 / UnitVal_
    End If
End Function

'ÆäËûÈ¨Òæ¹¤¾ßÍ¶×ÊÔÚ³ÖÓÐÆÚ¼äµÄÍ¶×ÊÊÕÒæ ,s_stmnote_invincome_20
Function s_stmnote_invincome_20(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_invincome_20 = WindFunc("s_stmnote_invincome_20", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_invincome_20) <> vbString Then
      s_stmnote_invincome_20 = s_stmnote_invincome_20 / UnitVal_
    End If
End Function

'ÆäËû·ÇÁ÷¶¯½ðÈÚ×Ê²úÔÚ³ÖÓÐÆÚ¼äµÄÍ¶×ÊÊÕÒæ ,s_stmnote_invincome_21
Function s_stmnote_invincome_21(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_invincome_21 = WindFunc("s_stmnote_invincome_21", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_invincome_21) <> vbString Then
      s_stmnote_invincome_21 = s_stmnote_invincome_21 / UnitVal_
    End If
End Function

'´¦ÖÃ½ðÈÚ¹¤¾ßÈ¡µÃµÄÍ¶×ÊÊÕÒæ ,s_stmnote_invincome_22
Function s_stmnote_invincome_22(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_invincome_22 = WindFunc("s_stmnote_invincome_22", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_invincome_22) <> vbString Then
      s_stmnote_invincome_22 = s_stmnote_invincome_22 / UnitVal_
    End If
End Function

'´¦ÖÃÕ®È¨Í¶×ÊÈ¡µÃµÄÍ¶×ÊÊÕÒæ ,s_stmnote_invincome_23
Function s_stmnote_invincome_23(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_invincome_23 = WindFunc("s_stmnote_invincome_23", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_invincome_23) <> vbString Then
      s_stmnote_invincome_23 = s_stmnote_invincome_23 / UnitVal_
    End If
End Function

'´¦ÖÃÆäËûÕ®È¨Í¶×ÊÈ¡µÃµÄÍ¶×ÊÊÕÒæ ,s_stmnote_invincome_24
Function s_stmnote_invincome_24(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_invincome_24 = WindFunc("s_stmnote_invincome_24", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_invincome_24) <> vbString Then
      s_stmnote_invincome_24 = s_stmnote_invincome_24 / UnitVal_
    End If
End Function

'´¦ÖÃÆäËûÈ¨Òæ¹¤¾ßÍ¶×ÊÈ¡µÃµÄÍ¶×ÊÊÕÒæ ,s_stmnote_invincome_25
Function s_stmnote_invincome_25(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_invincome_25 = WindFunc("s_stmnote_invincome_25", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_invincome_25) <> vbString Then
      s_stmnote_invincome_25 = s_stmnote_invincome_25 / UnitVal_
    End If
End Function

'´¦ÖÃÆäËû·ÇÁ÷¶¯½ðÈÚ×Ê²úÈ¡µÃµÄÍ¶×ÊÊÕÒæ ,s_stmnote_invincome_26
Function s_stmnote_invincome_26(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_invincome_26 = WindFunc("s_stmnote_invincome_26", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_invincome_26) <> vbString Then
      s_stmnote_invincome_26 = s_stmnote_invincome_26 / UnitVal_
    End If
End Function

'´û¿îÓà¶î_ÖÐ³¤ÆÚ¹«Ë¾Àà´û¿î ,s_stmnote_bank_850
Function s_stmnote_bank_850(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional DataType_ As Byte = 2, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_bank_850 = WindFunc("s_stmnote_bank_850", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, DataType_)
    If VarType(s_stmnote_bank_850) <> vbString Then
      s_stmnote_bank_850 = s_stmnote_bank_850 / UnitVal_
    End If
End Function

'²»Á¼´û¿îÓà¶î_ÖÐ³¤ÆÚ¹«Ë¾Àà´û¿î ,s_stmnote_bank_851
Function s_stmnote_bank_851(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional DataType_ As Byte = 2, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_bank_851 = WindFunc("s_stmnote_bank_851", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, DataType_)
    If VarType(s_stmnote_bank_851) <> vbString Then
      s_stmnote_bank_851 = s_stmnote_bank_851 / UnitVal_
    End If
End Function

'²»Á¼´û¿îÂÊ_ÖÐ³¤ÆÚ¹«Ë¾Àà´û¿î ,s_stmnote_bank_852
Function s_stmnote_bank_852(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional DataType_ As Byte = 2) As Variant
    s_stmnote_bank_852 = WindFunc("s_stmnote_bank_852", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, DataType_)
End Function

'´û¿îÆ½¾ùÓà¶î_ÖÐ³¤ÆÚ¹«Ë¾Àà´û¿î ,s_stmnote_bank_853
Function s_stmnote_bank_853(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional DataType_ As Byte = 2, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_bank_853 = WindFunc("s_stmnote_bank_853", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, DataType_)
    If VarType(s_stmnote_bank_853) <> vbString Then
      s_stmnote_bank_853 = s_stmnote_bank_853 / UnitVal_
    End If
End Function

'´û¿îÀûÏ¢ÊÕÈë_ÖÐ³¤ÆÚ¹«Ë¾Àà´û¿î ,s_stmnote_bank_854
Function s_stmnote_bank_854(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional DataType_ As Byte = 2, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_bank_854 = WindFunc("s_stmnote_bank_854", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, DataType_)
    If VarType(s_stmnote_bank_854) <> vbString Then
      s_stmnote_bank_854 = s_stmnote_bank_854 / UnitVal_
    End If
End Function

'´û¿îÆ½¾ùÊÕÒæÂÊ_ÖÐ³¤ÆÚ¹«Ë¾Àà´û¿î ,s_stmnote_bank_855
Function s_stmnote_bank_855(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional DataType_ As Byte = 2) As Variant
    s_stmnote_bank_855 = WindFunc("s_stmnote_bank_855", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, DataType_)
End Function

'´û¿îÓà¶î_¶ÌÆÚ¹«Ë¾Àà´û¿î ,s_stmnote_bank_856
Function s_stmnote_bank_856(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional DataType_ As Byte = 2, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_bank_856 = WindFunc("s_stmnote_bank_856", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, DataType_)
    If VarType(s_stmnote_bank_856) <> vbString Then
      s_stmnote_bank_856 = s_stmnote_bank_856 / UnitVal_
    End If
End Function

'²»Á¼´û¿îÓà¶î_¶ÌÆÚ¹«Ë¾Àà´û¿î ,s_stmnote_bank_857
Function s_stmnote_bank_857(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional DataType_ As Byte = 2, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_bank_857 = WindFunc("s_stmnote_bank_857", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, DataType_)
    If VarType(s_stmnote_bank_857) <> vbString Then
      s_stmnote_bank_857 = s_stmnote_bank_857 / UnitVal_
    End If
End Function

'²»Á¼´û¿îÂÊ_¶ÌÆÚ¹«Ë¾Àà´û¿î ,s_stmnote_bank_858
Function s_stmnote_bank_858(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional DataType_ As Byte = 2) As Variant
    s_stmnote_bank_858 = WindFunc("s_stmnote_bank_858", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, DataType_)
End Function

'´û¿îÆ½¾ùÓà¶î_¶ÌÆÚ¹«Ë¾Àà´û¿î ,s_stmnote_bank_859
Function s_stmnote_bank_859(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional DataType_ As Byte = 2, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_bank_859 = WindFunc("s_stmnote_bank_859", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, DataType_)
    If VarType(s_stmnote_bank_859) <> vbString Then
      s_stmnote_bank_859 = s_stmnote_bank_859 / UnitVal_
    End If
End Function

'´û¿îÀûÏ¢ÊÕÈë_¶ÌÆÚ¹«Ë¾Àà´û¿î ,s_stmnote_bank_860
Function s_stmnote_bank_860(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional DataType_ As Byte = 2, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_bank_860 = WindFunc("s_stmnote_bank_860", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, DataType_)
    If VarType(s_stmnote_bank_860) <> vbString Then
      s_stmnote_bank_860 = s_stmnote_bank_860 / UnitVal_
    End If
End Function

'´û¿îÆ½¾ùÊÕÒæÂÊ_¶ÌÆÚ¹«Ë¾Àà´û¿î ,s_stmnote_bank_861
Function s_stmnote_bank_861(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional DataType_ As Byte = 2) As Variant
    s_stmnote_bank_861 = WindFunc("s_stmnote_bank_861", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_, DataType_)
End Function

'½èÐÂ»¹¾ÉÄ¼×Ê½ð¶î ,b_info_fuamtnewbrwn
Function b_info_fuamtnewbrwn(WINDCODE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    b_info_fuamtnewbrwn = WindFunc("b_info_fuamtnewbrwn", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"))
    If VarType(b_info_fuamtnewbrwn) <> vbString Then
      b_info_fuamtnewbrwn = b_info_fuamtnewbrwn / UnitVal_
    End If
End Function

'³¥»¹ÓÐÏ¢Õ®ÎñÄ¼×Ê½ð¶î ,b_info_fuamtrepibdb
Function b_info_fuamtrepibdb(WINDCODE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    b_info_fuamtrepibdb = WindFunc("b_info_fuamtrepibdb", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"))
    If VarType(b_info_fuamtrepibdb) <> vbString Then
      b_info_fuamtrepibdb = b_info_fuamtrepibdb / UnitVal_
    End If
End Function

'²¹³äÁ÷¶¯×Ê½ðÄ¼×Ê½ð¶î ,b_info_fuamtspmwkcpt
Function b_info_fuamtspmwkcpt(WINDCODE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    b_info_fuamtspmwkcpt = WindFunc("b_info_fuamtspmwkcpt", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"))
    If VarType(b_info_fuamtspmwkcpt) <> vbString Then
      b_info_fuamtspmwkcpt = b_info_fuamtspmwkcpt / UnitVal_
    End If
End Function

'ÏîÄ¿½¨ÉèÄ¼×Ê½ð¶î ,b_info_fuamtprojcnstr
Function b_info_fuamtprojcnstr(WINDCODE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    b_info_fuamtprojcnstr = WindFunc("b_info_fuamtprojcnstr", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"))
    If VarType(b_info_fuamtprojcnstr) <> vbString Then
      b_info_fuamtprojcnstr = b_info_fuamtprojcnstr / UnitVal_
    End If
End Function

' 2025/05/29
'Á÷Í¨¹É¶«Í¨¹ýÈÚ×ÊÈÚÈ¯³Ö¹ÉÊý ,s_holder_liqmrgnsrt
Function s_holder_liqmrgnsrt(WINDCODE_ As Variant, DEALDATE_ As Variant, TopN_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_holder_liqmrgnsrt = WindFunc("s_holder_liqmrgnsrt", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(DEALDATE_), TopN_)
    If VarType(s_holder_liqmrgnsrt) <> vbString Then
      s_holder_liqmrgnsrt = s_holder_liqmrgnsrt / UnitVal_
    End If
End Function

'ETFÍ¶×Ê·¶Î§·ÖÀà ,f_eft_invsttype
Function f_eft_invsttype(WINDCODE_ As Variant, FundGroup_ As Integer) As Variant
    f_eft_invsttype = WindFunc("f_eft_invsttype", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), FundGroup_)
End Function

'¾³ÍâÈËÉíÔÙ±£ÏÕÒµÎñ:·Ö±£·ÑÊÕÈë ,s_stmnote_olrinsur
Function s_stmnote_olrinsur(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_olrinsur = WindFunc("s_stmnote_olrinsur", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_olrinsur) <> vbString Then
      s_stmnote_olrinsur = s_stmnote_olrinsur / UnitVal_
    End If
End Function

'¾³ÍâÈËÉíÔÙ±£ÏÕÒµÎñ:·Ö±£·ÑÊÕÈë(Í¬±ÈÔö³¤ÂÊ) ,s_stmnote_olrinsuryoy
Function s_stmnote_olrinsuryoy(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte) As Variant
    s_stmnote_olrinsuryoy = WindFunc("s_stmnote_olrinsuryoy", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
End Function

'¾³Íâ´¢ÐîÐÍÔÙ±£ÏÕÒµÎñ:·Ö±£·ÑÊÕÈë ,s_stmnote_osrinsur
Function s_stmnote_osrinsur(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_osrinsur = WindFunc("s_stmnote_osrinsur", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_osrinsur) <> vbString Then
      s_stmnote_osrinsur = s_stmnote_osrinsur / UnitVal_
    End If
End Function

'¾³Íâ´¢ÐîÐÍÔÙ±£ÏÕÒµÎñ:·Ö±£·ÑÊÕÈë(Í¬±ÈÔö³¤ÂÊ) ,s_stmnote_osrinsuryoy
Function s_stmnote_osrinsuryoy(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte) As Variant
    s_stmnote_osrinsuryoy = WindFunc("s_stmnote_osrinsuryoy", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
End Function

'ÆäËû¾³ÍâÒµÎñ:·Ö±£·ÑÊÕÈë ,s_stmnote_otherobsin
Function s_stmnote_otherobsin(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_otherobsin = WindFunc("s_stmnote_otherobsin", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_otherobsin) <> vbString Then
      s_stmnote_otherobsin = s_stmnote_otherobsin / UnitVal_
    End If
End Function

'ÆäËû¾³ÍâÒµÎñ:·Ö±£·ÑÊÕÈë(Í¬±ÈÔö³¤ÂÊ) ,s_stmnote_otherobsinyoy
Function s_stmnote_otherobsinyoy(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte) As Variant
    s_stmnote_otherobsinyoy = WindFunc("s_stmnote_otherobsinyoy", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
End Function

'Çø¼ä»Ø³·(Ïà¶ÔÇ°ÆÚ¸ßµã) ,f_risk_drawdown
Function f_risk_drawdown(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant) As Variant
    f_risk_drawdown = WindFunc("f_risk_drawdown", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(StartDate_), GetValidDate(EndDate_))
End Function

'·¢Éú¶î-½á¹¹ÐÔ´æ¿î×ÔÓÐ×Ê½ð ,s_stmnote_cfm1
Function s_stmnote_cfm1(WINDCODE_ As Variant, REPORTDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_cfm1 = WindFunc("s_stmnote_cfm1", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_))
    If VarType(s_stmnote_cfm1) <> vbString Then
      s_stmnote_cfm1 = s_stmnote_cfm1 / UnitVal_
    End If
End Function

'·¢Éú¶î-½á¹¹ÐÔ´æ¿îÄ¼¼¯×Ê½ð ,s_stmnote_cfm2
Function s_stmnote_cfm2(WINDCODE_ As Variant, REPORTDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_cfm2 = WindFunc("s_stmnote_cfm2", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_))
    If VarType(s_stmnote_cfm2) <> vbString Then
      s_stmnote_cfm2 = s_stmnote_cfm2 / UnitVal_
    End If
End Function

'ÐéÊµÅÌ±È(ºÏÔ¼) ,fut_ra_coposiware
Function fut_ra_coposiware(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    fut_ra_coposiware = WindFunc("fut_ra_coposiware", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_))
End Function

'ÐéÊµÅÌ±È(Æ·ÖÖ) ,fut_ra_vaposiware
Function fut_ra_vaposiware(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    fut_ra_vaposiware = WindFunc("fut_ra_vaposiware", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_))
End Function

'ICEÃÞ»¨Î´µã¼ÛÂòµ¥ ,fut_oi_unpribu
Function fut_oi_unpribu(WINDCODE_ As Variant, TRADEDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    fut_oi_unpribu = WindFunc("fut_oi_unpribu", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_))
    If VarType(fut_oi_unpribu) <> vbString Then
      fut_oi_unpribu = fut_oi_unpribu / UnitVal_
    End If
End Function

'ICEÃÞ»¨Î´µã¼ÛÂôµ¥ ,fut_oi_unprise
Function fut_oi_unprise(WINDCODE_ As Variant, TRADEDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    fut_oi_unprise = WindFunc("fut_oi_unprise", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_))
    If VarType(fut_oi_unprise) <> vbString Then
      fut_oi_unprise = fut_oi_unprise / UnitVal_
    End If
End Function

'ÆÚ»õ¹«Ë¾»áÔ±³Ö²ÖÏÞ¶î ,fut_limit_futu
Function fut_limit_futu(WINDCODE_ As Variant, TRADEDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    fut_limit_futu = WindFunc("fut_limit_futu", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_))
    If VarType(fut_limit_futu) <> vbString Then
      fut_limit_futu = fut_limit_futu / UnitVal_
    End If
End Function

'·ÇÆÚ»õ¹«Ë¾»áÔ±³Ö²ÖÏÞ¶î ,fut_limit_nonfu
Function fut_limit_nonfu(WINDCODE_ As Variant, TRADEDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    fut_limit_nonfu = WindFunc("fut_limit_nonfu", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_))
    If VarType(fut_limit_nonfu) <> vbString Then
      fut_limit_nonfu = fut_limit_nonfu / UnitVal_
    End If
End Function

'¿Í»§³Ö²ÖÏÞ¶î ,fut_limit_cust
Function fut_limit_cust(WINDCODE_ As Variant, TRADEDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    fut_limit_cust = WindFunc("fut_limit_cust", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_))
    If VarType(fut_limit_cust) <> vbString Then
      fut_limit_cust = fut_limit_cust / UnitVal_
    End If
End Function

'×ÔÈ»ÈË¿Í»§³Ö²ÖÏÞ¶î ,fut_limit_indi
Function fut_limit_indi(WINDCODE_ As Variant, TRADEDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    fut_limit_indi = WindFunc("fut_limit_indi", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_))
    If VarType(fut_limit_indi) <> vbString Then
      fut_limit_indi = fut_limit_indi / UnitVal_
    End If
End Function

'2025/06/04
'Ö¤¼à»á»ù½ð·ÖÀà ,f_info_csrctype
Function f_info_csrctype(WINDCODE_ As Variant) As Variant
    f_info_csrctype = WindFunc("f_info_csrctype", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"))
End Function

'ÑÐ·¢·ÑÓÃ(TTM) ,s_fa_rde_ttm
Function s_fa_rde_ttm(WINDCODE_ As Variant, REPORTDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    s_fa_rde_ttm = WindFunc("s_fa_rde_ttm", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_))
    If VarType(s_fa_rde_ttm) <> vbString Then
      s_fa_rde_ttm = s_fa_rde_ttm / UnitVal_
    End If
End Function

'»¥ÈÏ»ù½ð¾³ÄÚ´úÀíÈË ,f_info_domesticagent
Function f_info_domesticagent(WINDCODE_ As Variant) As Variant
    f_info_domesticagent = WindFunc("f_info_domesticagent", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"))
End Function

'»ù½ðÖ÷´úÂë(¹Ù·½) ,f_info_fundmaincodeofficial
Function f_info_fundmaincodeofficial(WINDCODE_ As Variant) As Variant
    f_info_fundmaincodeofficial = WindFunc("f_info_fundmaincodeofficial", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"))
End Function

'ÆÕ»ÝÐÍÐ¡Î¢ÆóÒµ´û¿îÓà¶î ,s_esg_pplb_wind
Function s_esg_pplb_wind(WINDCODE_ As Variant, REPORTDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    s_esg_pplb_wind = WindFunc("s_esg_pplb_wind", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_))
    If VarType(s_esg_pplb_wind) <> vbString Then
      s_esg_pplb_wind = s_esg_pplb_wind / UnitVal_
    End If
End Function

'REITsÔËÓª¹ÜÀíÍ³³ï»ú¹¹ ,f_info_reitsoca
Function f_info_reitsoca(WINDCODE_ As Variant) As Variant
    f_info_reitsoca = WindFunc("f_info_reitsoca", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"))
End Function

'REITsÔËÓª¹ÜÀíÊµÊ©»ú¹¹ ,f_info_reitsoia
Function f_info_reitsoia(WINDCODE_ As Variant) As Variant
    f_info_reitsoia = WindFunc("f_info_reitsoia", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"))
End Function

'2025/06/05
'ÆÚÈ¨ÖÐ¼ÛÒþº¬²¨¶¯ÂÊ ,w_anal_mid_impliedvol
Function w_anal_mid_impliedvol(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    w_anal_mid_impliedvol = WindFunc("w_anal_mid_impliedvol", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_))
End Function

'¼ÙÆÚË³ÑÓÌìÊý ,b_info_deferraldays
Function b_info_deferraldays(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    b_info_deferraldays = WindFunc("b_info_deferraldays", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(TRADEDATE_))
End Function

'ÏÂÒ»ÐÐÈ¨ÈÕ ,b_anal_nextexercisedate
Function b_anal_nextexercisedate(WINDCODE_ As Variant, DEALDATE_ As Variant, TYPE_ As String) As Variant
    b_anal_nextexercisedate = WindFunc("b_anal_nextexercisedate", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_), TYPE_)
End Function

'2025/06/12
'ÆÚÄ©Ê£Óà×Ê²ú³Ø½è¿îÈË»§Êý ,b_abs_endborrower
Function b_abs_endborrower(WINDCODE_ As Variant, DEALDATE_ As Variant) As Variant
    b_abs_endborrower = WindFunc("b_abs_endborrower", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_))
End Function

'²»Á¼ABSÆÚÄ©±¾Ï¢Óà¶î ,b_abs_endnplbal
Function b_abs_endnplbal(WINDCODE_ As Variant, DEALDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    b_abs_endnplbal = WindFunc("b_abs_endnplbal", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_))
    If VarType(b_abs_endnplbal) <> vbString Then
      b_abs_endnplbal = b_abs_endnplbal / UnitVal_
    End If
End Function

'²»Á¼ABÆÚ¼äºÏ¼Æ±¾Ï¢»ØÊÕ½ð¶î ,b_abs_recoverycash
Function b_abs_recoverycash(WINDCODE_ As Variant, DEALDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    b_abs_recoverycash = WindFunc("b_abs_recoverycash", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_))
    If VarType(b_abs_recoverycash) <> vbString Then
      b_abs_recoverycash = b_abs_recoverycash / UnitVal_
    End If
End Function

'Ö¤È¯¼ò³ÆÌáÈ¡Wind´úÂë(¿ÉÑ¡½»Ò×Ëù) ,to_windcode1
Function to_windcode1(SECNAME_ As String, ExchangeType_ As String) As Variant
    to_windcode1 = WindFunc("to_windcode1", 2, 1, SECNAME_, ExchangeType_)
End Function

'ÑÐ·¢Í¶Èë×Ê±¾»¯µÄ±ÈÖØ ,s_stmnote_rdexp_pct
Function s_stmnote_rdexp_pct(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte) As Variant
    s_stmnote_rdexp_pct = WindFunc("s_stmnote_rdexp_pct", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
End Function

'2025/06/16
'½»Ò×´úÂë×ªWind´úÂë ,code_windcode
Function code_windcode(stock As String, ExchangeType_ As String) As Variant
    code_windcode = WindFunc("code_windcode", 2, 1, stock, ExchangeType_)
End Function

'Êµ¼Ê·ÖÅä½ð¶î(±¾ÆÚ) ,f_anal_reits_actdist
Function f_anal_reits_actdist(WINDCODE_ As Variant, REPORTDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    f_anal_reits_actdist = WindFunc("f_anal_reits_actdist", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_))
    If VarType(f_anal_reits_actdist) <> vbString Then
      f_anal_reits_actdist = f_anal_reits_actdist / UnitVal_
    End If
End Function

'µ¥Î»Êµ¼Ê·ÖÅä½ð¶î(±¾ÆÚ) ,f_anal_reits_unitactdist
Function f_anal_reits_unitactdist(WINDCODE_ As Variant, REPORTDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    f_anal_reits_unitactdist = WindFunc("f_anal_reits_unitactdist", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_))
    If VarType(f_anal_reits_unitactdist) <> vbString Then
      f_anal_reits_unitactdist = f_anal_reits_unitactdist / UnitVal_
    End If
End Function

'µ¥¼¾¶È.Êµ¼Ê·ÖÅä½ð¶î(±¾ÆÚ) ,f_qanal_reits_actdist
Function f_qanal_reits_actdist(WINDCODE_ As Variant, REPORTDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    f_qanal_reits_actdist = WindFunc("f_qanal_reits_actdist", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_))
    If VarType(f_qanal_reits_actdist) <> vbString Then
      f_qanal_reits_actdist = f_qanal_reits_actdist / UnitVal_
    End If
End Function

'µ¥¼¾¶È.Êµ¼Ê·ÖÅä½ð¶î(±¾ÄêÀÛ¼Æ) ,f_qanal_reits_cumactdist
Function f_qanal_reits_cumactdist(WINDCODE_ As Variant, REPORTDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    f_qanal_reits_cumactdist = WindFunc("f_qanal_reits_cumactdist", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_))
    If VarType(f_qanal_reits_cumactdist) <> vbString Then
      f_qanal_reits_cumactdist = f_qanal_reits_cumactdist / UnitVal_
    End If
End Function

'µ¥¼¾¶È.µ¥Î»Êµ¼Ê·ÖÅä½ð¶î(±¾ÆÚ) ,f_qanal_reits_unitactdist
Function f_qanal_reits_unitactdist(WINDCODE_ As Variant, REPORTDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    f_qanal_reits_unitactdist = WindFunc("f_qanal_reits_unitactdist", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_))
    If VarType(f_qanal_reits_unitactdist) <> vbString Then
      f_qanal_reits_unitactdist = f_qanal_reits_unitactdist / UnitVal_
    End If
End Function

'µ¥¼¾¶È.µ¥Î»Êµ¼Ê·ÖÅä½ð¶î(±¾ÄêÀÛ¼Æ) ,f_qanal_reits_unitcumactdist
Function f_qanal_reits_unitcumactdist(WINDCODE_ As Variant, REPORTDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    f_qanal_reits_unitcumactdist = WindFunc("f_qanal_reits_unitcumactdist", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_))
    If VarType(f_qanal_reits_unitcumactdist) <> vbString Then
      f_qanal_reits_unitcumactdist = f_qanal_reits_unitcumactdist / UnitVal_
    End If
End Function

'×îÓÅ±¨Âò¼Û ,w_dq_quote_bid
Function w_dq_quote_bid(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    w_dq_quote_bid = WindFunc("w_dq_quote_bid", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_))
End Function

'×îÓÅ±¨Âô¼Û ,w_dq_quote_ask
Function w_dq_quote_ask(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    w_dq_quote_ask = WindFunc("w_dq_quote_ask", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_))
End Function

'×îÓÅ±¨ÖÐ¼Û ,w_dq_quote_mid
Function w_dq_quote_mid(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    w_dq_quote_mid = WindFunc("w_dq_quote_mid", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_))
End Function

'Ö÷Óª¹¹³É(°´ÏúÊÛÄ£Ê½)-ÏîÄ¿Ãû³Æ ,s_segment_sm_item
Function s_segment_sm_item(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN_ As Byte) As Variant
    s_segment_sm_item = WindFunc("s_segment_sm_item", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TopN_)
End Function

'Ö÷Óª¹¹³É(°´ÏúÊÛÄ£Ê½)-ÏîÄ¿ÊÕÈë ,s_segment_sm_sales
Function s_segment_sm_sales(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_segment_sm_sales = WindFunc("s_segment_sm_sales", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TopN_)
    If VarType(s_segment_sm_sales) <> vbString Then
      s_segment_sm_sales = s_segment_sm_sales / UnitVal_
    End If
End Function

'Ö÷Óª¹¹³É(°´ÏúÊÛÄ£Ê½)-ÏîÄ¿³É±¾ ,s_segment_sm_cost
Function s_segment_sm_cost(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_segment_sm_cost = WindFunc("s_segment_sm_cost", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TopN_)
    If VarType(s_segment_sm_cost) <> vbString Then
      s_segment_sm_cost = s_segment_sm_cost / UnitVal_
    End If
End Function

'Ö÷Óª¹¹³É(°´ÏúÊÛÄ£Ê½)-ÏîÄ¿Ã«Àû ,s_segment_sm_profit
Function s_segment_sm_profit(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_segment_sm_profit = WindFunc("s_segment_sm_profit", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TopN_)
    If VarType(s_segment_sm_profit) <> vbString Then
      s_segment_sm_profit = s_segment_sm_profit / UnitVal_
    End If
End Function

'Ö÷Óª¹¹³É(°´ÏúÊÛÄ£Ê½)-ÏîÄ¿Ã«ÀûÂÊ ,s_segment_sm_gpmargin
Function s_segment_sm_gpmargin(WINDCODE_ As Variant, REPORTDATE_ As Variant, TopN_ As Byte) As Variant
    s_segment_sm_gpmargin = WindFunc("s_segment_sm_gpmargin", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TopN_)
End Function

'¼ÛÖµ×´Ì¬ ,w_info_moneyness
Function w_info_moneyness(WINDCODE_ As Variant, TRADEDATE_ As Variant) As Variant
    w_info_moneyness = WindFunc("w_info_moneyness", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_))
End Function

'±êµÄÆ·ÖÖ´úÂë ,w_info_undly_variety
Function w_info_undly_variety(WINDCODE_ As Variant) As Variant
    w_info_undly_variety = WindFunc("w_info_undly_variety", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"))
End Function

'Ö¤È¯ÀàÐÍ(ÆÚÈ¨ÓÃ) ,w_info_op_cat
Function w_info_op_cat(WINDCODE_ As Variant, Level_ As String) As Variant
    w_info_op_cat = WindFunc("w_info_op_cat", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), Level_)
End Function

' 2025/06/17
'Êµ¼Ê¿ØÖÆÈË³Ö¹É±ÈÀý ,s_controller_pct
Function s_controller_pct(WINDCODE_ As Variant, DEALDATE_ As Variant) As Variant
    s_controller_pct = WindFunc("s_controller_pct", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(DEALDATE_))
End Function

'Æ·ÖÖÒþº¬²¨¶¯ÂÊÇúÃæ(°´¼ÛÖµ×´Ì¬) ,w_info_m_vol_surface
Function w_info_m_vol_surface(WINDCODE_ As Variant, TRADEDATE_ As Variant, Moneyness As String, Term_ As String, Construction As String, Exercisetype As String, Multipliertype As String) As Variant
    w_info_m_vol_surface = WindFunc("w_info_m_vol_surface", 7, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(TRADEDATE_), Moneyness, Term_, Construction, Exercisetype, Multipliertype)
End Function

' 2025/06/18
'Ô¤²âPS ,s_val_estps
Function s_val_estps(WINDCODE_ As Variant, TRADEDATE_ As Variant, Year_ As Integer) As Variant
    s_val_estps = WindFunc("s_val_estps", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_), Year_)
End Function

' 2025/06/19
'´©Í¸ÐÅÓÃÖ÷ÌåÖÐÎÄ¼ò³Æ ,b_abs_penetrateactrualdebtor_abbr
Function b_abs_penetrateactrualdebtor_abbr(WINDCODE_ As Variant) As Variant
    b_abs_penetrateactrualdebtor_abbr = WindFunc("b_abs_penetrateactrualdebtor_abbr", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"))
End Function

'Õ®ÎñÖ÷ÌåÖÐÎÄ¼ò³Æ ,b_info_issuer_abbr
Function b_info_issuer_abbr(WINDCODE_ As Variant) As Variant
    b_info_issuer_abbr = WindFunc("b_info_issuer_abbr", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"))
End Function

'2025/06/24
'Ìõ¼þVaR ,f_risk_cvar
Function f_risk_cvar(WINDCODE_ As Variant, StartDate_ As Variant, EndDate_ As Variant, Optional Cycle_ As Integer = 2, Optional Confidence_ As Double = 0.95, Optional Calc_ As Integer = 1) As Variant
    f_risk_cvar = WindFunc("f_risk_cvar", 6, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(StartDate_), GetValidDate(EndDate_), Cycle_, Confidence_, Calc_)
End Function

'ÕÇµø(ÊÕÅÌ¼Û) ,fut_dq_change_close
Function fut_dq_change_close(WINDCODE_ As Variant, TRADEDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    fut_dq_change_close = WindFunc("fut_dq_change_close", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(TRADEDATE_))
    If VarType(fut_dq_change_close) <> vbString Then
      fut_dq_change_close = fut_dq_change_close / UnitVal_
    End If
End Function

'2025/06/26
'·¢ÐÐÈË½ðÈÚ»ú¹¹ÀàÐÍ ,b_info_fintyothbi
Function b_info_fintyothbi(WINDCODE_ As Variant) As Variant
    b_info_fintyothbi = WindFunc("b_info_fintyothbi", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"))
End Function

'2025/06/26
'ÆÚÈ¨½»Ò×ÊÖÐø·Ñ ,w_info_tradefee
Function w_info_tradefee(WINDCODE_ As Variant, DEALDATE_ As Variant) As Variant
    w_info_tradefee = WindFunc("w_info_tradefee", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(DEALDATE_))
End Function

'ÆÚÈ¨Æ½½ñÊÖÐø·Ñ ,w_info_dailyclosefee
Function w_info_dailyclosefee(WINDCODE_ As Variant, DEALDATE_ As Variant) As Variant
    w_info_dailyclosefee = WindFunc("w_info_dailyclosefee", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(DEALDATE_))
End Function

'ÆÚÈ¨Ì×±£ÊÖÐø·Ñ ,w_info_hedgefee
Function w_info_hedgefee(WINDCODE_ As Variant, DEALDATE_ As Variant) As Variant
    w_info_hedgefee = WindFunc("w_info_hedgefee", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(DEALDATE_))
End Function

'ÆÚÈ¨ÐÐÈ¨ÂÄÔ¼ÊÖÐø·Ñ ,w_info_exercisefee
Function w_info_exercisefee(WINDCODE_ As Variant, DEALDATE_ As Variant) As Variant
    w_info_exercisefee = WindFunc("w_info_exercisefee", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "W"), GetValidDate(DEALDATE_))
End Function

'2025/06/30
'È«²¿³Ö¹ÉÆ½¾ùÊÐÓ¯ÂÊ ,f_allstock_pe
Function f_allstock_pe(WINDCODE_ As Variant, REPORTDATE_ As Variant) As Variant
    f_allstock_pe = WindFunc("f_allstock_pe", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_))
End Function

'È«²¿³Ö¹ÉÆ½¾ùÊÐ¾»ÂÊ ,f_allstock_pb
Function f_allstock_pb(WINDCODE_ As Variant, REPORTDATE_ As Variant) As Variant
    f_allstock_pb = WindFunc("f_allstock_pb", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"), GetValidDate(REPORTDATE_))
End Function

'ËùÊô»ù½ð¸ÅÄîÀà±ð ,f_info_concepttype
Function f_info_concepttype(WINDCODE_ As Variant) As Variant
    f_info_concepttype = WindFunc("f_info_concepttype", 1, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "F"))
End Function

'Ê£ÓàÆÚÏÞ(Ã¿¸öÐÐÈ¨ÈÕ) ,b_info_termnote3
Function b_info_termnote3(WINDCODE_ As Variant, Cycle_ As Integer, TRADEDATE_ As Variant) As Variant
    b_info_termnote3 = WindFunc("b_info_termnote3", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Cycle_, GetValidDate(TRADEDATE_))
End Function

'Ê£ÓàÆÚÏÞ(ÏÂÒ»ÐÐÈ¨ÈÕ) ,b_info_termnote4
Function b_info_termnote4(WINDCODE_ As Variant, Cycle_ As Integer, TRADEDATE_ As Variant) As Variant
    b_info_termnote4 = WindFunc("b_info_termnote4", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), Cycle_, GetValidDate(TRADEDATE_))
End Function

' 2025/07/02
'ÆäËû¶ÌÆÚÐ½³ê:±¾ÆÚÔö¼Ó ,s_stmnote_stoem_add
Function s_stmnote_stoem_add(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_stoem_add = WindFunc("s_stmnote_stoem_add", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_stoem_add) <> vbString Then
      s_stmnote_stoem_add = s_stmnote_stoem_add / UnitVal_
    End If
End Function

'ÆäËû¶ÌÆÚÐ½³ê:ÆÚ³õÓà¶î ,s_stmnote_stoem_sb
Function s_stmnote_stoem_sb(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_stoem_sb = WindFunc("s_stmnote_stoem_sb", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_stoem_sb) <> vbString Then
      s_stmnote_stoem_sb = s_stmnote_stoem_sb / UnitVal_
    End If
End Function

'ÆäËû¶ÌÆÚÐ½³ê:ÆÚÄ©Óà¶î ,s_stmnote_stoem_eb
Function s_stmnote_stoem_eb(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_stoem_eb = WindFunc("s_stmnote_stoem_eb", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_stoem_eb) <> vbString Then
      s_stmnote_stoem_eb = s_stmnote_stoem_eb / UnitVal_
    End If
End Function

'ÆäËû¶ÌÆÚÐ½³ê:±¾ÆÚ¼õÉÙ ,s_stmnote_stoem_de
Function s_stmnote_stoem_de(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_stoem_de = WindFunc("s_stmnote_stoem_de", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_stoem_de) <> vbString Then
      s_stmnote_stoem_de = s_stmnote_stoem_de / UnitVal_
    End If
End Function

'ÆóÒµÄê½ð½É·Ñ:±¾ÆÚÔö¼Ó ,s_stmnote_cpc_add
Function s_stmnote_cpc_add(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_cpc_add = WindFunc("s_stmnote_cpc_add", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_cpc_add) <> vbString Then
      s_stmnote_cpc_add = s_stmnote_cpc_add / UnitVal_
    End If
End Function

'ÆóÒµÄê½ð½É·Ñ:ÆÚ³õÓà¶î ,s_stmnote_cpc_sb
Function s_stmnote_cpc_sb(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_cpc_sb = WindFunc("s_stmnote_cpc_sb", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_cpc_sb) <> vbString Then
      s_stmnote_cpc_sb = s_stmnote_cpc_sb / UnitVal_
    End If
End Function

'ÆóÒµÄê½ð½É·Ñ:ÆÚÄ©Óà¶î ,s_stmnote_cpc_eb
Function s_stmnote_cpc_eb(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_cpc_eb = WindFunc("s_stmnote_cpc_eb", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_cpc_eb) <> vbString Then
      s_stmnote_cpc_eb = s_stmnote_cpc_eb / UnitVal_
    End If
End Function

'ÆóÒµÄê½ð½É·Ñ:±¾ÆÚ¼õÉÙ ,s_stmnote_cpc_de
Function s_stmnote_cpc_de(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_cpc_de = WindFunc("s_stmnote_cpc_de", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_cpc_de) <> vbString Then
      s_stmnote_cpc_de = s_stmnote_cpc_de / UnitVal_
    End If
End Function

'µ÷Õûºó±íÄÚÍâ×Ê²úÓà¶î ,s_stmnote_bank_alb
Function s_stmnote_bank_alb(WINDCODE_ As Variant, REPORTDATE_ As Variant, TYPE_ As Byte, Optional UnitVal_ As Double = 1) As Variant
    s_stmnote_bank_alb = WindFunc("s_stmnote_bank_alb", 3, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(REPORTDATE_), TYPE_)
    If VarType(s_stmnote_bank_alb) <> vbString Then
      s_stmnote_bank_alb = s_stmnote_bank_alb / UnitVal_
    End If
End Function

'´æÁ¿Õ®È¯Óà¶î(°´·¢ÐÐ·½Ê½) ,b_fina_totalamount_meth
Function b_fina_totalamount_meth(WINDCODE_ As Variant, BondType_ As Integer, DEALDATE_ As Variant, Issue_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    b_fina_totalamount_meth = WindFunc("b_fina_totalamount_meth", 4, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), BondType_, GetValidDate(DEALDATE_), Issue_)
    If VarType(b_fina_totalamount_meth) <> vbString Then
      b_fina_totalamount_meth = b_fina_totalamount_meth / UnitVal_
    End If
End Function

'Ó¦¸¶ÕË¿îÖÜ×ªÌìÊý(ÕûÌå·¨) ,sec_fa_apturndays_overall_chn
Function sec_fa_apturndays_overall_chn(REPORTDATE_ As Variant) As Variant
    sec_fa_apturndays_overall_chn = WindFunc("sec_fa_apturndays_overall_chn", 1, 1, GetValidDate(REPORTDATE_))
End Function

'Ó¦¸¶ÕË¿îÖÜ×ªÌìÊý(ËãÊõÆ½¾ù) ,sec_fa_apturndays_avg_chn
Function sec_fa_apturndays_avg_chn(REPORTDATE_ As Variant) As Variant
    sec_fa_apturndays_avg_chn = WindFunc("sec_fa_apturndays_avg_chn", 1, 1, GetValidDate(REPORTDATE_))
End Function

'Ó¦¸¶ÕË¿îÖÜ×ªÌìÊý(ÕûÌå·¨) ,sec_fa_apturndays_overall_glb
Function sec_fa_apturndays_overall_glb(REPORTDATE_ As Variant) As Variant
    sec_fa_apturndays_overall_glb = WindFunc("sec_fa_apturndays_overall_glb", 1, 1, GetValidDate(REPORTDATE_))
End Function

'Ó¦¸¶ÕË¿îÖÜ×ªÌìÊý(ËãÊõÆ½¾ù) ,sec_fa_apturndays_avg_glb
Function sec_fa_apturndays_avg_glb(REPORTDATE_ As Variant) As Variant
    sec_fa_apturndays_avg_glb = WindFunc("sec_fa_apturndays_avg_glb", 1, 1, GetValidDate(REPORTDATE_))
End Function

'2025/07/03
'Áú»¢°ñ¾»ÂòÈë¶î ,s_abnormaltrade_netbuy
Function s_abnormaltrade_netbuy(WINDCODE_ As Variant, TRADEDATE_ As Variant, Optional UnitVal_ As Double = 1) As Variant
    s_abnormaltrade_netbuy = WindFunc("s_abnormaltrade_netbuy", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "S"), GetValidDate(TRADEDATE_))
    If VarType(s_abnormaltrade_netbuy) <> vbString Then
      s_abnormaltrade_netbuy = s_abnormaltrade_netbuy / UnitVal_
    End If
End Function

'ÊÇ·ñº¬È¨Õ®(Ö§³ÖÀúÊ·) ,b_info_embeddedopt_his
Function b_info_embeddedopt_his(WINDCODE_ As Variant, DEALDATE_ As Variant) As Variant
    b_info_embeddedopt_his = WindFunc("b_info_embeddedopt_his", 2, WindCodeXY(WINDCODE_), WindCodeVals(WINDCODE_, "B"), GetValidDate(DEALDATE_))
End Function


