Imports System.Data.SqlClient
Imports System.IO
Imports System.Web.Script.Serialization
Imports System.Web
Public Class z05VT

#Region "InitSqlCode"
    Public Function InitSqlCode(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",STOCK_ID,entry_no) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ','','')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z00Common.InitSqlCode> " & ex.Message)
        End Try
    End Function

    Public Function InitSqlCode4hpvidt01(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode4hpvidt01 = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ") VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT [unique] FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode4hpvidt01 = dsTemp.Tables(0).Rows(0)!unique.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z00Common.InitSqlCode> " & ex.Message)
        End Try
    End Function

    Public Function InitSqlCode4hpINVT01(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode4hpINVT01 = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",STOCK_ID) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ','" & Strings.Left("SY" & New Random().Next, 6) & "')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT CODE FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode4hpINVT01 = dsTemp.Tables(0).Rows(0)!CODE.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z00Common.InitSqlCode4hpINVT01> " & ex.Message)
        End Try
    End Function

    Public Function InitSqlCode4hpvcmm01(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode4hpvcmm01 = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",stock_id) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ','" & Strings.Left(New Random().Next, 6) & "')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT rowid FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode4hpvcmm01 = dsTemp.Tables(0).Rows(0)!rowid.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z00Common.InitSqlCode> " & ex.Message)
        End Try
    End Function
#End Region

    Public Sub pDirectCaseType(ByVal LSstock_id As String)
        Dim LScondition0 As String
        LScondition0 = " Where Stock_Id = '" & LSstock_id & "' "
        Dim DsHPINVT01 As New DataSet
        DsHPINVT01 = cls00Connection.getDataSetZW("Select * from HPINVT01 " & LScondition0)
        If UCase(GetDsValue(DsHPINVT01, "pur_type")) <> "DC" Then Exit Sub
        cls00Connection.UpdateDataZW("DELETE FROM hpvidt01 WHERE  (TYPEPS='S' or SubCode ='VEIS') AND stockid='" & cls00Regional.String_Filter(LSstock_id) & "' AND (SOURCE IS NULL OR SOURCE='') AND SOURCEREF='ZWSA:' + LTRIM(RTRIM(STOCKID)) ")

        Dim Dshpvidt01 As New DataSet
        Dim STRIMPORT As String = "SELECT * FROM hpvidt01  WHERE  (TYPEPS='P' or SubCode ='VEIP') AND stockid='" & cls00Regional.String_Filter(LSstock_id) & "' AND (SOURCE IS NULL OR SOURCE='')  AND SOURCEREF='ZWPA:' + LTRIM(RTRIM(STOCKID))  ORDER BY entry_no  "
        Dshpvidt01 = cls00Connection.getDataSetZW(STRIMPORT)

        For i = 0 To RowCount(Dshpvidt01) - 1
            Dim SubClass As String = GetDsValue(Dshpvidt01, "SubClass", i)
            Dim Amount As Decimal = Val(GetDsValue(Dshpvidt01, "Amount", i))
            Dim Gst_Amt As Decimal = Val(GetDsValue(Dshpvidt01, "Gst_Amt", i))
            Dim Remark As String = GetDsValue(Dshpvidt01, "Remark", i)
            Dim CostType As String = GetDsValue(Dshpvidt01, "CostType", i)
            Dim GST_YN As String = GetDsValue(Dshpvidt01, "GST_YN", i)
            Dim gst_type As String = GetDsValue(Dshpvidt01, "gst_type", i)
            Dim LedgerCode As String = GetDsValue(Dshpvidt01, "LedgerCode", i)
            Dim SubLedgerCode As String = GetDsValue(Dshpvidt01, "SubLedgerCode", i)
            Dim Gst_Rate As Decimal = Val(GetDsValue(Dshpvidt01, "Gst_Rate", i))
            Dim OAmount As Decimal = Val(GetDsValue(Dshpvidt01, "OAmount", i))
            Dim OGst_Amt As Decimal = Val(GetDsValue(Dshpvidt01, "OGst_Amt", i))

            If SubClass.StartsWith("VEHCOST") Then
                Select Case UCase(Strings.Left(GetDsValue(DsHPINVT01, "GST_mtd"), 2).Trim)
                    Case "GM", "G", ""
                        SubClass = "VEHVALUEGM"
                    Case "DP", "D"
                        SubClass = "VEHVALUEDM"
                    Case "SR", "S"
                        SubClass = "VEHVALUESR"
                    Case "ZR", "Z"
                        SubClass = "VEHVALUEZR"
                    Case Else
                        SubClass = "VEHVALUE"
                End Select
            Else
                Select Case SubClass
                    Case "PARFPURC"
                        SubClass = "PARFSALES"
                    Case "COEPURC"
                        SubClass = "COESALES"
                    Case "OTHRADD"
                        SubClass = "" '"OTHRADD"
                    Case Else
                        SubClass = ""
                End Select
            End If
            Dim DsSubClass As New DataSet
            DsSubClass = cls00Connection.getDataSetZW88("select * from HPSBCL88 where SUBCODE='VEQU' AND subclass='" & SubClass & "' ")
            If RowCount(DsSubClass) > 0 And SubClass <> "" Then
                Remark = GetDsValue(DsSubClass, "DESCRIPTION")
                gst_type = GetDsValue(DsSubClass, "gsttype")
                Gst_Rate = cls00GST.Gst_Rate(gst_type)
                Gst_Amt = Math.Round(Amount * Gst_Rate / 100, 2)
                CostType = GetDsValue(DsSubClass, "SOCostType")
                LedgerCode = GetDsValue(DsSubClass, "SOLedgerCode")
                SubLedgerCode = GetDsValue(DsSubClass, "SOSubLedgerCode")
                OGst_Amt = Math.Round(OAmount * Gst_Rate / 100, 2)
            End If
            If SubClass = "" Then SubClass = "OTHRADD"
            DsSubClass.Clear() : DsSubClass.Dispose()
            STRIMPORT = "INSERT INTO hpvidt01 (StockID,Entry_No,Entry_Dt,TypePS,Journal_No,Journal_Dt,Amount,Gst_Amt,Vendor,VendInv,Remark,Source,SubClass,SubCode,CostType,DOCTYPE,GST_YN,ENTRYSTAFF,ENTRYDATE,lastaddeditstaff,lastaddeditdate,CUSTCODE,CUSTNAME,gst_type,LedgerCode,SubLedgerCode,Gst_Rate,Pur_Agmt,Sell_Agmt,SourceRef,SourceSQLID,OAmount,OGst_Amt) values(" &
                                  "'" & LSstock_id & "','" & GenerateEntry_No() & "',convert(datetime,'" & Now.Date & "',103),'S','" & GetDsValue(DsHPINVT01, "Sell_Inv") & "'," & IIf(IsDate(GetDsValue(DsHPINVT01, "Sell_invdt")), " CONVERT(DATETIME,'" & GetDsValue(DsHPINVT01, "Sell_invdt") & "',103) ", " CONVERT(DATETIME,'" & Now.Date & "',103) ") & "," &
                                Amount & "," & Gst_Amt & ",'" & GetDsValue(Dshpvidt01, "Vendor", i) & "','" & GetDsValue(Dshpvidt01, "VendInv", i) & "','" & cls00Regional.String_Filter(Remark) & "','" & GetDsValue(Dshpvidt01, "Source", i) & "','" & SubClass & "'," &
                                "'VEIS','" & CostType & "','" & GetDsValue(Dshpvidt01, "DOCTYPE", i) & "','" & GST_YN & "','" & vpStaffId & "',CONVERT(DATETIME,'" & Now.Date & "',103),'" & vpStaffId & "',CONVERT(DATETIME,'" & Now.Date & "',103)," &
                                "'" & GetDsValue(Dshpvidt01, "CUSTCODE", i) & "','" & GetDsValue(Dshpvidt01, "CUSTNAME", i) & "','" & gst_type & "','" & LedgerCode & "','" & SubLedgerCode & "'," &
                                Gst_Rate & ",'" & GetDsValue(Dshpvidt01, "Pur_Agmt", i) & "','" & GetDsValue(DsHPINVT01, "Sell_Agmt") & "','ZWSA:" & Trim(LSstock_id) & "','" & GetDsValue(Dshpvidt01, "SourceSQLID", i) & "'," & OAmount & "," & OGst_Amt & ")"
            cls00Connection.UpdateDataZW(STRIMPORT)
        Next i
        Call cls05VT.pRecalculateStockMaster_4SalesAgreement(LSstock_id)
    End Sub

    Private Function GenerateEntry_No() As String
        Dim ds As New DataSet, MSentry_no As String
        ds = cls00Connection.getDataSetZW("SELECT * FROM hpcompvs" & vpScreenType & "")
        MSentry_no = Trim(Str(GetDsValue(ds, "vpts_no")))
        MSentry_no = Year(Now.Date) & "-" & Strings.Right("00000" + MSentry_no, 5)
        GenerateEntry_No = MSentry_no
        cls00Connection.UpdateDataZW("UPDATE hpcompvs" & vpScreenType & " SET vpts_no=vpts_no+1")
        ds.Clear() : ds.Dispose()
    End Function

    Public Sub pRecalculateStockMaster(ByVal LSstock_id As String)
        Try
            If LSstock_id = "" Then Exit Sub
            Dim LScondition0 As String
            LScondition0 = " Where Stock_Id = '" & LSstock_id & "' "

            Call pRecalculatePuchaseAgrDet(LSstock_id)

            Dim DsHPINVT01 As New DataSet
            DsHPINVT01 = cls00Connection.getDataSetZW("Select * from HPINVT01 " & LScondition0)
            If GetDsValue(DsHPINVT01, "RecalculateYN") = "N" Then Exit Sub
            If RowCount(DsHPINVT01) > 0 Then
                cls00Connection.UpdateDataZW("update hpvidt01 SET Pur_Agmt='" & GetDsValue(DsHPINVT01, "Pur_Agmt") & "' WHERE  (TYPEPS='P' or SubCode ='VEIP') AND stockid='" _
                & cls00Regional.String_Filter(LSstock_id) & "' AND (SOURCE IS NULL OR SOURCE='')  AND SOURCEREF='ZWPA:' + LTRIM(RTRIM(STOCKID))  ")
            End If
            DsHPINVT01.Clear() : DsHPINVT01.Dispose()

            'base
            cls00Connection.UpdateDataZW("update HPINVT01 set PurRDTAX6=(select sum(isnull(amount,0)) from hpvidt01 where  subclass='RDTAX6' and (TYPEPS='P' or subcode='VEIP') AND stockid='" & cls00Regional.String_Filter(LSstock_id) & "' ) " & LScondition0)
            cls00Connection.UpdateDataZW("update HPINVT01 set PurRDTAX12=(select sum(isnull(amount,0)) from hpvidt01 where  subclass='RDTAX12 ' and (TYPEPS='P' or subcode='VEIP') AND stockid='" & cls00Regional.String_Filter(LSstock_id) & "' ) " & LScondition0)
            cls00Connection.UpdateDataZW("update HPINVT01 set PurRegFee=(select sum(isnull(amount,0)) from hpvidt01 where  subclass='REGFEE' and (TYPEPS='P' or subcode='VEIP') AND stockid='" & cls00Regional.String_Filter(LSstock_id) & "' ) " & LScondition0)
            cls00Connection.UpdateDataZW("update HPINVT01 set PurCEVS=(select sum(isnull(amount,0)) from hpvidt01 where  subclass='CEVS' and (TYPEPS='P' or subcode='VEIP') AND stockid='" & cls00Regional.String_Filter(LSstock_id) & "' ) " & LScondition0)
            cls00Connection.UpdateDataZW("update HPINVT01 set paCOE=(select sum(isnull(amount,0)) from hpvidt01 where  subclass='COEPURC' and (TYPEPS='P' or subcode='VEIP') AND stockid='" & cls00Regional.String_Filter(LSstock_id) & "' AND (SOURCE IS NULL OR SOURCE='')  AND SOURCEREF='ZWPA:' + LTRIM(RTRIM(STOCKID)) ) " & LScondition0)

            cls00Connection.UpdateDataZW("update HPINVT01 set paPARF=(select sum(isnull(amount,0)) from hpvidt01 where  subclass='PARFPURC' and (TYPEPS='P' or subcode='VEIP') AND stockid='" & cls00Regional.String_Filter(LSstock_id) & "' AND (SOURCE IS NULL OR SOURCE='')  AND SOURCEREF='ZWPA:' + LTRIM(RTRIM(STOCKID)) ) " & LScondition0)

            cls00Connection.UpdateDataZW("update HPINVT01 set paVEHCOST=(select sum(isnull(amount,0)) from hpvidt01 where  subclass='VEHCOST' and (TYPEPS='P' or subcode='VEIP') AND stockid='" & cls00Regional.String_Filter(LSstock_id) & "' AND (SOURCE IS NULL OR SOURCE='')  AND SOURCEREF='ZWPA:' + LTRIM(RTRIM(STOCKID)) ) " & LScondition0)

            cls00Connection.UpdateDataZW("update HPINVT01 set paOTHERS=(select sum(isnull(amount,0)) from hpvidt01 where  subclass<>'COEPURC'  and  subclass<>'PARFPURC'  and subclass<>'VEHCOST'  and (TYPEPS='P' or subcode='VEIP') AND stockid='" & cls00Regional.String_Filter(LSstock_id) & "' AND (SOURCE IS NULL OR SOURCE='')  AND SOURCEREF='ZWPA:' + LTRIM(RTRIM(STOCKID)) " & ") " & LScondition0)
            cls00Connection.UpdateDataZW("update HPINVT01 set paCOSTVALUE=isnull(paCOE,0)+isnull(paPARF,0)+isnull(paVEHCOST,0)+isnull(paOTHERS,0) " & LScondition0)

            cls00Connection.UpdateDataZW("update HPINVT01 set paGST=(select sum(isnull(GST_AMT,0)) from hpvidt01 where   (TYPEPS='P' or subcode='VEIP') AND stockid='" & cls00Regional.String_Filter(LSstock_id) & "' AND (SOURCE IS NULL OR SOURCE='')  AND SOURCEREF='ZWPA:' + LTRIM(RTRIM(STOCKID)) ) " & LScondition0)

            'orig
            cls00Connection.UpdateDataZW("update HPINVT01 set paOCOE=(select sum(isnull(Oamount,0)) from hpvidt01 where  subclass='COEPURC' and (TYPEPS='P' or subcode='VEIP') AND stockid='" & cls00Regional.String_Filter(LSstock_id) & "' AND (SOURCE IS NULL OR SOURCE='')  AND SOURCEREF='ZWPA:' + LTRIM(RTRIM(STOCKID)) ) " & LScondition0)
            cls00Connection.UpdateDataZW("update HPINVT01 set paOPARF=(select sum(isnull(Oamount,0)) from hpvidt01 where  subclass='PARFPURC' and (TYPEPS='P' or subcode='VEIP') AND stockid='" & cls00Regional.String_Filter(LSstock_id) & "' AND (SOURCE IS NULL OR SOURCE='')  AND SOURCEREF='ZWPA:' + LTRIM(RTRIM(STOCKID)) ) " & LScondition0)
            cls00Connection.UpdateDataZW("update HPINVT01 set paOVEHCOST=(select sum(isnull(Oamount,0)) from hpvidt01 where  subclass='VEHCOST' and (TYPEPS='P' or subcode='VEIP') AND stockid='" & cls00Regional.String_Filter(LSstock_id) & "' AND (SOURCE IS NULL OR SOURCE='')  AND SOURCEREF='ZWPA:' + LTRIM(RTRIM(STOCKID)) ) " & LScondition0)
            cls00Connection.UpdateDataZW("update HPINVT01 set paOOTHERS=(select sum(isnull(Oamount,0)) from hpvidt01 where  subclass<>'COEPURC'  and  subclass<>'PARFPURC'  and subclass<>'VEHCOST'  and (TYPEPS='P' or subcode='VEIP') AND stockid='" & cls00Regional.String_Filter(LSstock_id) & "' AND (SOURCE IS NULL OR SOURCE='')  AND SOURCEREF='ZWPA:' + LTRIM(RTRIM(STOCKID)) " & ") " & LScondition0)
            cls00Connection.UpdateDataZW("update HPINVT01 set paOCOSTVALUE=isnull(paOCOE,0)+isnull(paOPARF,0)+isnull(paOVEHCOST,0)+isnull(paOOTHERS,0) " & LScondition0)
            cls00Connection.UpdateDataZW("update HPINVT01 set paOGST=(select sum(isnull(OGST_AMT,0)) from hpvidt01 where   (TYPEPS='P' or subcode='VEIP') AND stockid='" & cls00Regional.String_Filter(LSstock_id) & "' AND (SOURCE IS NULL OR SOURCE='')  AND SOURCEREF='ZWPA:' + LTRIM(RTRIM(STOCKID)) ) " & LScondition0)
            cls00Connection.UpdateDataZW("update HPINVT01 set costTCOE=(select sum(isnull(amount,0)) from hpvidt01 where  subclass='COEPURC' and (TYPEPS='P' or subcode='VEIP') AND stockid='" & cls00Regional.String_Filter(LSstock_id) & "' ) " & LScondition0)
            cls00Connection.UpdateDataZW("update HPINVT01 set costTPARF=(select sum(isnull(amount,0)) from hpvidt01 where  subclass='PARFPURC' and (TYPEPS='P' or subcode='VEIP') AND stockid='" & cls00Regional.String_Filter(LSstock_id) & "'  ) " & LScondition0)
            cls00Connection.UpdateDataZW("update HPINVT01 set costTVEHCOST=(select sum(isnull(amount,0)) from hpvidt01 where  subclass='VEHCOST' and (TYPEPS='P' or subcode='VEIP') AND stockid='" & cls00Regional.String_Filter(LSstock_id) & "'  ) " & LScondition0)
            cls00Connection.UpdateDataZW("update HPINVT01 set costTOTHERS=(select sum(isnull(amount,0)) from hpvidt01 where subclass='OTHRADD' and (TYPEPS='P' or subcode='VEIP') AND stockid='" & cls00Regional.String_Filter(LSstock_id) & "'  " & ") " & LScondition0)
            cls00Connection.UpdateDataZW("update HPINVT01 set costTVALUE=isnull(costTCOE,0) +isnull(costTPARF,0) +isnull(costTVEHCOST,0)+isnull(costTOTHERS,0)" & LScondition0)
            cls00Connection.UpdateDataZW("update HPINVT01 set costTGST=(select sum(isnull(GST_AMT,0)) from hpvidt01 where  (TYPEPS='P' or subcode='VEIP') AND stockid='" & cls00Regional.String_Filter(LSstock_id) & "'  ) " & LScondition0)
            cls00Connection.UpdateDataZW("update HPINVT01 set PaSettled=(select sum(isnull(amount,0)) from hpvpts01 where  SUBCODE='VEPU'  AND stock_id='" & cls00Regional.String_Filter(LSstock_id) & "'  ) " & LScondition0)
            cls00Connection.UpdateDataZW("update HPINVT01 set PaOSettled=(select sum(isnull(amount,0)) from hpvpts01 where  SUBCODE='VEPU' AND stock_id='" & cls00Regional.String_Filter(LSstock_id) & "'  ) " & LScondition0)

            Dim ds As New DataSet
            ds = cls00Connection.getDataSetZW("select sum(isnull(Oamount,0)) as x from hpvpts01 where  SUBCODE='VEPU' AND stock_id='" & cls00Regional.String_Filter(LSstock_id) & "' ")
            If RowCount(ds) > 0 Then
                If Val(GetDsValue(ds, "x")) <> 0 Then
                    cls00Connection.UpdateDataZW("update HPINVT01 set PaOSettled=" & Val(GetDsValue(ds, "x")) & " " & LScondition0)
                End If
            End If
            ds.Clear() : ds.Dispose()

            cls00Connection.UpdateDataZW("update HPINVT01 set pur_price=isnull(costTVEHCOST,0),coe_pur=isnull(costTCOE,0),parf_pur=isnull(costTPARF,0) where Stock_id='" & cls00Regional.String_Filter(LSstock_id) & "'") ',gst_pur=ISNULL(costTGST,0)
            Call pCalFlr_Interest(LSstock_id)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub pRecalculatePuchaseAgrDet(ByVal LSstock_id As String)
        Try
            If LSstock_id = "" Then Exit Sub
            Dim LScondition0 As String
            LScondition0 = " Where Stock_Id = '" & LSstock_id & "' "
            Dim DsHPINVT01 As New DataSet
            DsHPINVT01 = cls00Connection.getDataSetZW("Select * from HPINVT01 " & LScondition0)
            If GetDsValue(DsHPINVT01, "RecalculateYN") = "N" Then Exit Sub
            Dim PaExchangeRate As Decimal = Val(GetDsValue(DsHPINVT01, "PaExchangeRate"))

            Dim LSsql As String = "SELECT [unique], GST_Type FROM hpvidt01 WHERE  TYPEPS='P' AND stockid='" & cls00Regional.String_Filter(LSstock_id) & "' AND (SOURCE IS NULL OR SOURCE='')  AND SOURCEREF='ZWPA:' + LTRIM(RTRIM(STOCKID))  ORDER BY entry_no"
            Dim DsHPVidt01 As New DataSet
            DsHPVidt01 = cls00Connection.getDataSetZW(LSsql)
            If RowCount(DsHPVidt01) > 0 Then
                For x = 0 To RowCount(DsHPVidt01) - 1
                    Call cls00Regional.ClearAllSearchItems()
                    Call cls00GST.Gst_Exist(GetDsValue(DsHPVidt01, "GST_Type", x))
                    If vpSearchItem5 = "" Then
                        vpSearchItem5 = "0"
                    End If
                    If GetDsValue(DsHPVidt01, "GST_Type", x) <> "GM" Then
                        cls00Connection.UpdateDataZW("update hpvidt01 set OGst_Amt=(isnull(OAmount,0)*" & vpSearchItem5 & ") * (isnull(Gst_Rate,0)/100) + IsNull(PADiffGSTO, 0),Amount=isnull(OAmount,0)* " & PaExchangeRate & " where [unique] =" & GetDsValue(DsHPVidt01, "unique", x))
                        cls00Connection.UpdateDataZW("update hpvidt01 set Gst_Amt=(isnull(Amount,0)*" & vpSearchItem5 & ") * (isnull(Gst_Rate,0)/100) + (CASE WHEN IsNull(OAmount, 0)=0 THEN 0 ELSE (IsNull(PADiffGSTO, 0) * IsNull(Amount, 0) / IsNull(OAmount, 0)) END) where [unique] =" & GetDsValue(DsHPVidt01, "unique", x))
                    End If
                Next x
            End If
            DsHPVidt01.Clear()
            DsHPVidt01.Dispose()
            DsHPINVT01.Clear()
            DsHPINVT01.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub pRecalculateStockMaster_4SalesAgreement(ByVal LSstock_id As String)
        If LSstock_id = "" Then Exit Sub
        Dim LScondition0 As String
        LScondition0 = " Where Stock_Id = '" & LSstock_id & "' "

        Dim DsHPINVT01 As New DataSet
        DsHPINVT01 = cls00Connection.getDataSetZW("Select * from HPINVT01 " & LScondition0)
        If GetDsValue(DsHPINVT01, "RecalculateYN") = "N" Then Exit Sub
        If RowCount(DsHPINVT01) > 0 Then
            cls00Connection.UpdateDataZW("update hpvidt01 SET Sell_Agmt='" & GetDsValue(DsHPINVT01, "Sell_Agmt") & "' WHERE stockid='" & cls00Regional.String_Filter(LSstock_id) & "' AND (TYPEPS='S' or SubCode ='VEIS') AND (SOURCE IS NULL OR SOURCE='')  AND SOURCEREF='ZWSA:' + LTRIM(RTRIM(STOCKID)) ")
        End If
        DsHPINVT01.Clear() : DsHPINVT01.Dispose()

        'init recalculate fields to zero
        cls00Connection.UpdateDataZW("update HPINVT01 set saVehValue=0,saPARFSales=0,saARF=0, saCOE=0,saOthers=0,saContra=0,saSalesValue=0,saGST=0,salesVehValue=0,salesPARFSales=0,salesARF=0,salesCOE=0,salesOthers=0,salesContra=0,salesSalesValue=0,salesGST=0,salesRTax6=0,salesRTax12=0,salesRegFee=0,salesCEVS=0 " & LScondition0)

        Dim saVehValue As Decimal = 0, saPARFSales As Decimal = 0, saARF As Decimal = 0, saCOE As Decimal = 0, saOthers As Decimal = 0, saContra As Decimal = 0

        Dim DsDet As New DataSet
        DsDet = cls00Connection.getDataSetZW("select * from hpvidt01 where   (TYPEPS='S' or subcode='VEIS') AND stockid='" & cls00Regional.String_Filter(LSstock_id) & "' AND (SOURCE IS NULL OR SOURCE='')  AND SOURCEREF='ZWSA:' + LTRIM(RTRIM(STOCKID)) ")
        If RowCount(DsDet) > 0 Then
            For x = 0 To RowCount(DsDet) - 1
                If UCase(GetDsValue(DsDet, "subclass", x)).StartsWith("VEHVALUE") Then
                    saVehValue = saVehValue + Val(GetDsValue(DsDet, "OAmount", x))
                    Continue For
                Else
                    Select Case UCase(GetDsValue(DsDet, "subclass", x))
                        Case "PARFSALES"
                            saPARFSales = saPARFSales + Val(GetDsValue(DsDet, "OAmount", x))
                        Case "COESALES"
                            saCOE = saCOE + Val(GetDsValue(DsDet, "OAmount", x))
                        Case "ARFSALES"
                            saARF = saARF + Val(GetDsValue(DsDet, "OAmount", x))
                        Case Else
                            Dim dssubclass As New DataSet
                            dssubclass = cls00Connection.getDataSetZW88("select * from HPSBCL88 where SUBCODE='VEQU' AND accttype='CONTRA' and subclass='" & GetDsValue(DsDet, "subclass", x) & "' ")
                            If RowCount(dssubclass) > 0 Then
                                saContra = saContra + Val(GetDsValue(DsDet, "OAmount", x))
                            Else
                                saOthers = saOthers + Val(GetDsValue(DsDet, "OAmount", x))
                            End If
                            dssubclass.Clear() : dssubclass.Dispose()
                    End Select
                End If

            Next x
        End If
        'update back fields
        cls00Connection.UpdateDataZW("update HPINVT01 set saVehValue=" & saVehValue & ",saPARFSales=" & saPARFSales & ",saARF=" & saARF & ",saCOE=" & saCOE & ",saOthers=" & saOthers & ",saContra=" & saContra & "  " & LScondition0)
        cls00Connection.UpdateDataZW("update HPINVT01 set saSalesValue=ISNULL(saVehValue,0)+ISNULL(saPARFSales,0)+ISNULL(saARF,0)+ISNULL(saCOE,0)+ISNULL(saOthers,0)+ISNULL(saContra,0) " & LScondition0)
        cls00Connection.UpdateDataZW("update HPINVT01 set saGST=(select sum(isnull(OGST_AMT,0)) from hpvidt01 where   (TYPEPS='S' or subcode='VEIS') AND stockid='" & cls00Regional.String_Filter(LSstock_id) & "' AND (SOURCE IS NULL OR SOURCE='')  AND SOURCEREF='ZWSA:' + LTRIM(RTRIM(STOCKID)) ) " & LScondition0)

        '***************************************************
        Dim salesVehValue As Decimal = 0, salesPARFSales As Decimal = 0, salesARF As Decimal = 0, salesCOE As Decimal = 0, salesOthers As Decimal = 0, salesContra As Decimal = 0,
            salesRTax6 As Decimal = 0, salesRTax12 As Decimal = 0, salesRegFee As Decimal = 0, salesCEVS As Decimal = 0
        Dim strCond As String = ""

        If Not GSIncludePL_RdTaxRegFeeCEVS Then
            strCond = " and subclass not in ('RDTAX12','RDTAX6','REGFEE','CEVS') "
        End If
        DsDet.Clear()
        DsDet = cls00Connection.getDataSetZW("select * from hpvidt01 where   (TYPEPS='S' or subcode='VEIS') AND stockid='" & cls00Regional.String_Filter(LSstock_id) & "'")
        If RowCount(DsDet) > 0 Then
            For x = 0 To RowCount(DsDet) - 1
                If UCase(GetDsValue(DsDet, "subclass", x)).StartsWith("VEHVALUE") Then
                    salesVehValue = salesVehValue + Val(GetDsValue(DsDet, "OAmount", x))
                    Continue For
                Else
                    Select Case UCase(GetDsValue(DsDet, "subclass", x))
                        Case "PARFSALES"
                            salesPARFSales = salesPARFSales + Val(GetDsValue(DsDet, "OAmount", x))
                        Case "COESALES"
                            salesCOE = salesCOE + Val(GetDsValue(DsDet, "OAmount", x))
                        Case "ARFSALES"
                            salesARF = salesARF + Val(GetDsValue(DsDet, "OAmount", x))
                        Case Else
                            Dim dssubclass As New DataSet
                            dssubclass = cls00Connection.getDataSetZW88("select * from HPSBCL88 where SUBCODE='VEQU' AND (accttype='CONTRA' OR subclass='CEVS') and subclass='" & GetDsValue(DsDet, "subclass", x) & "' " & strCond)
                            If GSIncludePL_RdTaxRegFeeCEVS = True Then
                                Select Case UCase(GetDsValue(DsDet, "subclass", x))
                                    Case "RDTAX6"
                                        salesRTax6 = salesRTax6 + Val(GetDsValue(DsDet, "OAmount", x))
                                        salesOthers = salesOthers + Val(GetDsValue(DsDet, "OAmount", x))
                                        Continue For
                                    Case "RDTAX12"
                                        salesRTax12 = salesRTax12 + Val(GetDsValue(DsDet, "OAmount", x))
                                        salesOthers = salesOthers + Val(GetDsValue(DsDet, "OAmount", x))
                                        Continue For
                                    Case "REGFEE"
                                        salesRegFee = salesRegFee + Val(GetDsValue(DsDet, "OAmount", x))
                                        salesOthers = salesOthers + Val(GetDsValue(DsDet, "OAmount", x))
                                        Continue For
                                    Case "CEVS"
                                        salesCEVS = salesCEVS + Val(GetDsValue(DsDet, "OAmount", x))
                                        salesOthers = salesOthers + Val(GetDsValue(DsDet, "OAmount", x))
                                        Continue For
                                End Select
                            End If

                            If RowCount(dssubclass) > 0 Then
                                salesContra = salesContra + Val(GetDsValue(DsDet, "OAmount", x))
                            Else
                                salesOthers = salesOthers + Val(GetDsValue(DsDet, "OAmount", x))
                            End If

                            dssubclass.Clear() : dssubclass.Dispose()
                    End Select
                End If
            Next x
        End If
        'update back fields
        cls00Connection.UpdateDataZW("update HPINVT01 set salesRTax6=" & salesRTax6 & ",salesRTax12=" & salesRTax12 & ",salesRegFee=" & salesRegFee & ",salesCEVS=" & salesCEVS & ",salesVehValue=" & salesVehValue & ",salesPARFSales=" & salesPARFSales & ",salesARF=" & salesARF & ",salesCOE=" & salesCOE & ",salesOthers=" & salesOthers & ",salesContra=" & salesContra & "  " & LScondition0)
        cls00Connection.UpdateDataZW("update HPINVT01 set salesSalesValue=ISNULL(salesVehValue,0)+ISNULL(salesPARFSales,0)+ISNULL(salesARF,0)+ISNULL(salesCOE,0)+ISNULL(salesOthers,0)+ISNULL(salesContra,0)" & LScondition0)
        cls00Connection.UpdateDataZW("update HPINVT01 set salesGST=(select sum(isnull(OGST_AMT,0)) from hpvidt01 where   (TYPEPS='S' or subcode='VEIS') AND stockid='" & cls00Regional.String_Filter(LSstock_id) & "' ) " & LScondition0)
        cls00Connection.UpdateDataZW("UPDATE A SET paValueOriginal=OAmount, paValueBase=Amount, " &
                                    "paGSTOriginal=OGst_Amt, paGSTBase=Gst_Amt From HPINVT01 A Inner Join " &
                                    "(SELECT StockID, SUM(OAmount) AS OAmount, SUM(Amount) AS Amount, SUM(OGst_Amt) AS OGst_Amt, SUM(Gst_Amt) AS Gst_Amt FROM HPVIDT01 " &
                                    "GROUP BY StockID) B " &
                                    "ON A.Stock_ID=B.StockID WHERE A.Stock_ID='" & cls00Regional.String_Filter(LSstock_id) & "'")

        DsDet.Clear() : DsDet.Dispose()
        cls00Connection.UpdateDataZW("update HPINVT01 set SaSettled=(select sum(isnull(OAmount,0)) from hpvpts01 where  SUBCODE='VESL' AND stock_id='" & cls00Regional.String_Filter(LSstock_id) & "'  ) " & LScondition0)
        cls00Connection.UpdateDataZW("update HPINVT01 set Sell_Price=isnull(salesVehValue,0),coe_sell=isnull(salesCOE,0),Parf_sell=isnull(salesPARFSales,0)+isnull(salesARF,0) from HPINVT01 where Stock_id='" & cls00Regional.String_Filter(LSstock_id) & "'") ',gst_sell=isnull(salesGST,0)

        Call pCalFlr_Interest(LSstock_id)
    End Sub

    Public Sub pCalFlr_Interest(ByVal Stockid As String)
        Try
            Dim dsHPINVT01 As New DataSet
            dsHPINVT01 = cls00Connection.getDataSet(" select * from HPINVT01 where stock_id='" & cls00Regional.String_Filter(Trim(Stockid)) & "'", vpConnStrZW)
            If Val(GetDsValue(dsHPINVT01, "flr_rate")) = 0 Then Exit Sub
            Dim EndDate As Date = Now.Date
            If IsDate(GetDsValue(dsHPINVT01, "flr_StartDate")) = False Then Exit Sub
            If CDate(GetDsValue(dsHPINVT01, "flr_StartDate")) > Now.Date Then Exit Sub

            If IsDate(GetDsValue(dsHPINVT01, "flr_EndDate")) = False Then
                If GSDefaultFloorEndDateEqualToSalesDate Then
                    If IsDate(GetDsValue(dsHPINVT01, "Sell_deldt")) = True Then
                        EndDate = CDate(GetDsValue(dsHPINVT01, "Sell_deldt"))
                        cls00Connection.UpdateDataZW("update HPINVT01 set flr_EndDate =convert(datetime,'" & GetDsValue(dsHPINVT01, "Sell_deldt") & "',103) where stock_id='" & cls00Regional.String_Filter(Trim(Stockid)) & "'")
                    End If
                End If
            Else
                EndDate = CDate(GetDsValue(dsHPINVT01, "flr_EndDate"))
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    'finish *********** Calculate profit/loss
    Public Sub PCalPL(ByVal Stockid As String, ByVal vSalesman As String, ByVal vBroker As String, ByVal vAction As String, Optional ByVal CalculateType As String = "")
        Try
            If Trim(Stockid) = "" Then Exit Sub
            If cls00Regional.StatusCheck("hpinvt01", "FSt", "Stock_id", Stockid, vpConnStrZW) = "F" Then Exit Sub
            If cls00Regional.StatusCheck("hpinvt01", "RecalculateYN", "Stock_id", Stockid, vpConnStrZW) = "N" Then Exit Sub

            If CalculateType = "" Then Call pRecalculateStockMaster(Stockid)
            If CalculateType = "" Then Call pRecalculateStockMaster_4SalesAgreement(Stockid)

            If CalculateType = "" Or CalculateType = "GST" Then cls00Connection.UpdateDataZW("update HPINVT01 set gst_pur=(select sum(isnull(GST_AMT,0)) from hpvidt01 where  (TYPEPS='P' or subcode='VEIP') and subclass='VEHCOST' AND stockid='" & cls00Regional.String_Filter(Stockid) & "'  ) where Stock_id='" & cls00Regional.String_Filter(Stockid) & "'")
            If CalculateType = "" Or CalculateType = "GST" Then cls00Connection.UpdateDataZW("update HPINVT01 set gst_sell=(select sum(isnull(GST_AMT,0)) from hpvidt01 where   (TYPEPS='S' or subcode='VEIS') and subclass like 'VEHVALUE%' AND stockid='" & cls00Regional.String_Filter(Stockid) & "' ) where Stock_id='" & cls00Regional.String_Filter(Stockid) & "'")

            If CalculateType = "" Then cls00Connection.UpdateDataZW("update HPINVT01 set gst_pay=0 from HPINVT01 where Stock_id='" & cls00Regional.String_Filter(Stockid) & "'")

            Dim strCond As String = ""

            If CalculateType = "" Then
                Dim dsHPINVT01 As New DataSet
                dsHPINVT01 = cls00Connection.getDataSet(" select * from HPINVT01 where stock_id='" & cls00Regional.String_Filter(Trim(Stockid)) & "'", vpConnStrZW)
                If RowCount(dsHPINVT01) <= 0 Then Exit Sub
                Dim MNttl_cost, MNttl_costY, MNttl_cgst As Decimal
                Dim MNttl_ParkChg As Decimal = 0, MNttl_MiscChg As Decimal = 0
                Dim MNttl_commp, MNttl_comms As Decimal
                Dim MNBroker1 As String, MNBroker2 As String, MNBR1_PAID As Decimal = 0, MNBR2_PAID As Decimal = 0 '[CHENGWENKAI]ST201304-199 1141 29042013

                Dim MNgross_pl, MNgst_pay As Decimal
                Dim LNplgst As Decimal

                Dim MNbr1_comm, MNbr2_comm As Decimal
                Dim LNplshare, LNnet_pl As Decimal
                Dim LNpur_price, LNsell_price, LNflr_int As Decimal
                Dim LNpur_coe, LNpur_parf, LNsell_coe, LNsell_parf As Decimal
                Dim LNbr1_pct, LNbr2_pct As Decimal
                Dim LSgst_mtd As String, LScalGstYN As String
                Dim LSBkShare As String
                Dim LNgstPct_pur, LNgstPct_sell As Long
                Dim LNgst_pur, LNgst_sell As Decimal

                MNttl_cost = Format2Value(GetDsValue(dsHPINVT01, "ttl_cost"))
                MNttl_costY = Format2Value(GetDsValue(dsHPINVT01, "ttl_costy"))
                MNttl_cgst = Format2Value(GetDsValue(dsHPINVT01, "ttl_cgst"))
                MNttl_commp = Format2Value(GetDsValue(dsHPINVT01, "ttl_commp"))
                MNttl_comms = Format2Value(GetDsValue(dsHPINVT01, "ttl_comms"))
                MNBroker1 = GetDsValue(dsHPINVT01, "Broker1")
                MNBroker2 = GetDsValue(dsHPINVT01, "Broker2")
                MNBR1_PAID = Format2Value(GetDsValue(dsHPINVT01, "BR1_PAID"))
                MNBR2_PAID = Format2Value(GetDsValue(dsHPINVT01, "BR2_PAID"))

                LSBkShare = Mid(GSspare, 15, 1) 'Before/After GST

                Dim CALSQL As String = ""
                Dim DS As New DataSet
                ' default is after

                CALSQL = "SELECT SUM(" & IIf(GSBrokerCommGst = "Y", "isnull(cvalue,0)+isnull(gst_amt,0)", "isnull(cvalue,0)") & ") AS ttl_cost,SUM(gst_amt) AS ttl_cgst FROM hpvcos01 WHERE stock_id='" & cls00Regional.String_Filter(Trim(Stockid)) & "'"
                DS = cls00Connection.getDataSet(CALSQL, vpConnStrZW)

                If RowCount(DS) > 0 Then
                    MNttl_cost = Val(GetDsValue(DS, "ttl_cost"))
                    MNttl_cgst = Val(GetDsValue(DS, "ttl_cgst"))
                End If
                DS.Clear()

                CALSQL = "SELECT SUM(" & IIf(GSBrokerCommGst = "Y", "isnull(cvalue,0)+isnull(gst_amt,0)", "isnull(cvalue,0)") & ") AS ttl_costy FROM hpvcos01 WHERE stock_id='" & cls00Regional.String_Filter(Trim(Stockid)) & "' AND cost_yn='Y' "
                DS = cls00Connection.getDataSet(CALSQL, vpConnStrZW)
                If RowCount(DS) > 0 Then
                    MNttl_costY = Val(GetDsValue(DS, "ttl_costy"))
                End If
                DS.Clear()

                CALSQL = "SELECT SUM(" & IIf(GSBrokerCommGst = "Y", "ISNULL(cvalue,0)+ISNULL(gst_amt,0)", "isnull(cvalue,0)") & ") AS ttl_ParkingChg FROM HPVPCOS01 WHERE stock_id='" & cls00Regional.String_Filter(Trim(Stockid)) & "' AND (MODE = '' OR MODE IS NULL) "
                DS = cls00Connection.getDataSet(CALSQL, vpConnStrZW)
                If RowCount(DS) > 0 Then
                    MNttl_ParkChg = Val(GetDsValue(DS, "ttl_ParkingChg"))
                    CALSQL = "UPDATE HPINVT01 SET Ttl_ParkingChg = " & MNttl_ParkChg & " WHERE stock_id='" & cls00Regional.String_Filter(Trim(Stockid)) & "'"
                    Call cls00Connection.UpdateDataZW(CALSQL)
                End If
                DS.Clear()

                CALSQL = "SELECT SUM(isnull(cvalue,0)) AS ttl_MiscChg FROM HPVPCOS01 WHERE stock_id='" & cls00Regional.String_Filter(Trim(Stockid)) & "' AND MODE = 'MISC' "
                DS = cls00Connection.getDataSet(CALSQL, vpConnStrZW)
                If RowCount(DS) > 0 Then
                    MNttl_MiscChg = Val(GetDsValue(DS, "ttl_MiscChg"))
                    CALSQL = "UPDATE HPINVT01 SET Ttl_MiscChg = " & MNttl_MiscChg & " WHERE stock_id='" & cls00Regional.String_Filter(Trim(Stockid)) & "'"
                    Call cls00Connection.UpdateDataZW(CALSQL)
                End If
                DS.Clear()

                If Val(GetDsValue(dsHPINVT01, "DeregBodyCost")) < 0 Then
                    MNttl_costY = MNttl_costY + Math.Abs(Val(GetDsValue(dsHPINVT01, "DeregBodyCost")))
                End If

                CALSQL = "SELECT SUM(ISNULL(commission,0)) AS ttl_commp FROM hpvcmm01 WHERE stock_id='" & cls00Regional.String_Filter(Trim(Stockid)) & "' AND type='P'"
                DS = cls00Connection.getDataSet(CALSQL, vpConnStrZW)
                If RowCount(DS) > 0 Then
                    MNttl_commp = Val(GetDsValue(DS, "ttl_commp"))
                End If
                DS.Clear()

                CALSQL = "SELECT SUM(ISNULL(commission,0)) AS ttl_comms  FROM hpvcmm01 WHERE stock_id='" & cls00Regional.String_Filter(Trim(Stockid)) & "' AND type='S' "
                DS = cls00Connection.getDataSet(CALSQL, vpConnStrZW)
                If RowCount(DS) > 0 Then
                    MNttl_comms = Val(GetDsValue(DS, "ttl_comms"))
                End If
                DS.Clear()

                If vSalesman = "" Then
                    If vBroker <> "" Then
                        If vAction = "R" Then
                            CALSQL = "SELECT SUM(ISNULL(ttl_paid,0)) AS ttl_paid  FROM hpvcmm01 WHERE stock_id='" & cls00Regional.String_Filter(Trim(Stockid)) & "' AND type='B' AND Salesman='" & cls00Regional.String_Filter(MNBroker1) & "' "
                            DS = cls00Connection.getDataSet(CALSQL, vpConnStrZW)
                            If RowCount(DS) > 0 Then
                                MNBR1_PAID = Val(GetDsValue(DS, "ttl_paid"))
                            End If
                            CALSQL = "UPDATE HPINVT01 SET BR1_PAID = " & MNBR1_PAID & " WHERE stock_id='" & cls00Regional.String_Filter(Trim(Stockid)) & "'"
                            Call cls00Connection.UpdateDataZW(CALSQL)
                            DS.Clear()

                            CALSQL = "SELECT SUM(ISNULL(ttl_paid,0)) AS ttl_paid  FROM hpvcmm01 WHERE stock_id='" & cls00Regional.String_Filter(Trim(Stockid)) & "' AND type='B' AND Salesman='" & cls00Regional.String_Filter(MNBroker2) & "' "
                            DS = cls00Connection.getDataSet(CALSQL, vpConnStrZW)
                            If RowCount(DS) > 0 Then
                                MNBR2_PAID = Val(GetDsValue(DS, "ttl_paid"))
                            End If
                            CALSQL = "UPDATE HPINVT01 SET BR2_PAID = " & MNBR2_PAID & " WHERE stock_id='" & cls00Regional.String_Filter(Trim(Stockid)) & "'"
                            Call cls00Connection.UpdateDataZW(CALSQL)
                            DS.Clear()
                        Else
                            If vBroker.ToUpper = "BROKER1" Then
                                CALSQL = "SELECT SUM(ISNULL(A.ttl_paid,0)) AS ttl_paid  FROM hpvcmm01 A LEFT OUTER JOIN " & vpSqlDatabase & ".dbo.m02PayvDet B ON A.Stock_ID=B.RefType AND A.SourceSQLID=B.Code WHERE A.stock_id='" & cls00Regional.String_Filter(Trim(Stockid)) & "' AND A.type='B' AND B.ITEMSUBCODE='BROKER1' "
                                DS = cls00Connection.getDataSet(CALSQL, vpConnStrZW)
                                If RowCount(DS) > 0 Then
                                    MNBR1_PAID = Val(GetDsValue(DS, "ttl_paid"))
                                End If
                                CALSQL = "UPDATE HPINVT01 SET BR1_PAID = " & MNBR1_PAID & " WHERE stock_id='" & cls00Regional.String_Filter(Trim(Stockid)) & "'"
                                Call cls00Connection.UpdateDataZW(CALSQL)
                                DS.Clear()
                            End If
                            If vBroker.ToUpper = "BROKER2" Then
                                CALSQL = "SELECT SUM(ISNULL(A.ttl_paid,0)) AS ttl_paid  FROM hpvcmm01 A LEFT OUTER JOIN " & vpSqlDatabase & ".dbo.m02PayvDet B ON A.Stock_ID=B.RefType AND A.SourceSQLID=B.Code WHERE A.stock_id='" & cls00Regional.String_Filter(Trim(Stockid)) & "' AND A.type='B' AND B.ITEMSUBCODE='BROKER2' "
                                DS = cls00Connection.getDataSet(CALSQL, vpConnStrZW)
                                If RowCount(DS) > 0 Then
                                    MNBR2_PAID = Val(GetDsValue(DS, "ttl_paid"))
                                End If
                                CALSQL = "UPDATE HPINVT01 SET BR2_PAID = " & MNBR2_PAID & " WHERE stock_id='" & cls00Regional.String_Filter(Trim(Stockid)) & "'"
                                Call cls00Connection.UpdateDataZW(CALSQL)
                                DS.Clear()
                            End If
                        End If
                    Else
                        Call pCalculateForBroker1(Stockid, MNBroker1)
                        Call pCalculateForBroker2(Stockid, MNBroker2)
                    End If
                Else
                    Call pCalculateForBroker1(Stockid, MNBroker1)
                    Call pCalculateForBroker2(Stockid, MNBroker2)
                End If

                DS = cls00Connection.getDataSet("SELECT * FROM hpinvt01 WHERE stock_id='" & cls00Regional.String_Filter(Trim(Stockid)) & "'", vpConnStrZW)
                LNpur_price = Val(GetDsValue(DS, "pur_price"))
                LNpur_coe = Val(GetDsValue(DS, "coe_pur"))
                LNpur_parf = Val(GetDsValue(DS, "parf_pur"))

                LNsell_price = Val(GetDsValue(DS, "Sell_Price"))
                LNsell_coe = Val(GetDsValue(DS, "coe_sell"))
                LNsell_parf = Val(GetDsValue(DS, "Parf_sell"))

                LNflr_int = Val(GetDsValue(DS, "flr_int"))
                LSgst_mtd = GetDsValue(DS, "gst_mtd")
                LNbr1_pct = Val(GetDsValue(DS, "br1_pct"))
                LNbr2_pct = Val(GetDsValue(DS, "br2_pct"))
                LNgstPct_pur = Val(GetDsValue(DS, "gstpct_pur"))
                LNgstPct_sell = Val(GetDsValue(DS, "gstpct_sell"))
                LNgst_pur = Val(GetDsValue(DS, "gst_pur"))
                LNgst_sell = Val(GetDsValue(DS, "gst_sell"))
                LScalGstYN = GetDsValue(DS, "CalGstYN")

                MNgross_pl = 0 : MNgst_pay = 0
                MNbr1_comm = 0 : MNbr2_comm = 0
                MNgross_pl = Val(GetDsValue(DS, "salesVehValue")) + Val(GetDsValue(DS, "salesPARFSales")) + Val(GetDsValue(DS, "salesARF")) + Val(GetDsValue(DS, "salesCOE")) _
                             - Val(GetDsValue(DS, "costTVEHCOST")) - Val(GetDsValue(DS, "costTPARF")) - Val(GetDsValue(DS, "costTCOE")) - Val(GetDsValue(DS, "ttl_ParkingChg")) _
                             - MNttl_cost - MNttl_commp - MNttl_comms - LNflr_int ''[CHENGWENKAI]ST201303-147 1453  22032013 + Val(GetDsValue(DS, "IncentiveAmt"))

                If GSIncludePL_RdTaxRegFeeCEVS Then
                    MNgross_pl += (Val(GetDsValue(DS, "salesRTax6")) + Val(GetDsValue(DS, "salesRTax12")) + Val(GetDsValue(DS, "salesRegFee")) + Val(GetDsValue(DS, "salesCEVS")) _
                                   - (Val(GetDsValue(DS, "PurRDTAX6")) + Val(GetDsValue(DS, "PurRDTAX12")) + Val(GetDsValue(DS, "PurRegFee")) + Val(GetDsValue(DS, "PurCEVS"))))
                End If

                Select Case LSgst_mtd
                    Case "G", "GM"   ' Gross Margin
                        If GetSoGSTMethod(Stockid) = "GM" Then
                            Dim SlsBodyNegCostDate As Date = CDate("01/01/1900")
                            Dim Sell_DT As Date = CDate("01/01/2050")
                            If IsDate(GSFrSlsBodyNegCost) Then SlsBodyNegCostDate = CDate(GSFrSlsBodyNegCost)
                            If IsDate(GetDsValue(DS, "Sell_Dt")) Then Sell_DT = CDate(GetDsValue(DS, "Sell_Dt"))

                            Dim TypeOfQuote As String = cls00Common.pGetFiledValue("HPQUOTE01", "TypeOfQuote", "QUOTENO", GetDsValue(DS, "QUOTENO"), vpConnStrZW)
                            If TypeOfQuote = "DV" AndAlso Val(GetDsValue(DS, "costTVEHCOST")) - Val(GetDsValue(DS, "salesPARFSales")) - Val(GetDsValue(DS, "salesARF")) - Val(GetDsValue(DS, "salesCOE")) < 0 AndAlso Sell_DT >= SlsBodyNegCostDate Then
                                LNplgst = Val(GetDsValue(DS, "salesVehValue"))
                            Else
                                If TypeOfQuote = "DV" AndAlso GSIncludePL_RdTaxRegFeeCEVS Then
                                    LNplgst = Val(GetDsValue(DS, "salesVehValue")) + Val(GetDsValue(DS, "salesPARFSales")) + Val(GetDsValue(DS, "salesARF")) + Val(GetDsValue(DS, "salesCOE")) + IIf(GSDeRegExcludeRoadTaxFromSalesInc = True, 0, Val(GetDsValue(DS, "salesRTax6")) + Val(GetDsValue(DS, "salesRTax12"))) _
                                                         - Val(GetDsValue(DS, "costTVEHCOST")) - Val(GetDsValue(DS, "costTPARF")) - Val(GetDsValue(DS, "costTCOE")) - MNttl_costY
                                Else
                                    LNplgst = Val(GetDsValue(DS, "salesVehValue")) + Val(GetDsValue(DS, "salesPARFSales")) + Val(GetDsValue(DS, "salesARF")) + Val(GetDsValue(DS, "salesCOE")) _
                                                           - Val(GetDsValue(DS, "costTVEHCOST")) - Val(GetDsValue(DS, "costTPARF")) - Val(GetDsValue(DS, "costTCOE")) - MNttl_costY
                                End If
                            End If

                            MNgst_pay = LNplgst / (100 + LNgstPct_sell) * LNgstPct_sell     '+ GNgstPct) * GNgstPct
                            ' no minus
                            MNgst_pay = Math.Round(MNgst_pay, 2)
                            If MNgst_pay < 0 Then MNgst_pay = 0
                            'LNgst_pur = 0   ': LNgst_sell = 0
                            LNgst_sell = MNgst_pay
                        Else
                            MNgst_pay = 0
                        End If
                    Case "D", "DP"
                        'LNplgst = Math.Round((Val(GetDsValue(DS, "salesVehValue")) + Val(GetDsValue(DS, "salesCOE")) + Val(GetDsValue(DS, "salesPARFSales")) + Val(GetDsValue(DS, "salesARF"))) / 2 * LNgstPct_sell / 100, 2) _
                        '                - Math.Round((Val(GetDsValue(DS, "costTVEHCOST")) + Val(GetDsValue(DS, "costTPARF")) + Val(GetDsValue(DS, "costTCOE"))) / 2 * LNgstPct_pur / 100, 2)
                        'MNgst_pay = LNplgst
                        'MNgst_pay = Math.Round(MNgst_pay, 2)
                        MNgst_pay = 0
                    Case "S", "SR"
                        'MNgst_pay = Math.Round(Val(GetDsValue(DS, "salesVehValue")) * LNgstPct_sell / 100, 2) - Math.Round(Val(GetDsValue(DS, "costTVEHCOST")) * LNgstPct_pur / 100, 2)
                        'If (LSgst_mtd = "S" Or LSgst_mtd = "SR") And LScalGstYN = "N" Then
                        '    MNgst_pay = 0
                        'End If
                        'MNgst_pay = Math.Round(MNgst_pay, 2)
                        MNgst_pay = 0
                    Case "E", "N", "EX", "NA"
                        LNgstPct_pur = 0 : LNgstPct_sell = 0
                        LNgst_pur = 0 : LNgst_sell = 0
                        MNgst_pay = 0
                End Select

                If LSBkShare = "B" Then
                    LNplshare = MNgross_pl
                Else
                    LNplshare = MNgross_pl - MNgst_pay
                End If

                Dim compsql As String = "SELECT decbroker FROM hpcomp01" & vpScreenType & ""
                Dim dscomp As New DataSet
                dscomp = cls00Connection.getDataSet(compsql, vpConnStrZW)
                Dim MIdecBroker As Integer = Val(GetDsValue(dscomp, "decbroker"))
                dscomp.Clear()
                dscomp.Dispose()

                If LNbr1_pct <> 0 Then
                    MNbr1_comm = LNplshare * LNbr1_pct / 100
                Else
                    MNbr1_comm = Format2Value(GetDsValue(DS, "br1_comm"))
                End If
                If LNbr2_pct <> 0 Then
                    MNbr2_comm = LNplshare * LNbr2_pct / 100
                Else
                    MNbr2_comm = Format2Value(GetDsValue(DS, "br2_comm"))
                End If
                LNnet_pl = MNgross_pl - MNgst_pay - MNbr1_comm - MNbr2_comm
                LNnet_pl = LNnet_pl + IIf(GSBrokerCommGst = "Y", MNttl_cgst, 0)

                Dim SalesComm As Decimal = Format2Value(GetDsValue(dsHPINVT01, "SalesComm"))
                Dim IncoyComm As Decimal = Format2Value(GetDsValue(dsHPINVT01, "incoyComm"))
                Dim IncentiveAmt As Decimal = Format2Value(GetDsValue(dsHPINVT01, "IncentiveAmt"))
                Dim FinalPL As Decimal = LNnet_pl + MNttl_MiscChg + MNttl_ParkChg + SalesComm + IncoyComm + IncentiveAmt
                If GSActFlrIntIncuPL = "Y" Then
                    If GetDsValue(dsHPINVT01, "ActFlrNoPL").ToUpper = "TRUE" Then
                        FinalPL = Format2Num(Format2Value(FinalPL) + (Format2Num(GetDsValue(dsHPINVT01, "flr_int"))))
                    Else
                        FinalPL = Format2Num(Format2Value(FinalPL) + (Format2Num(GetDsValue(dsHPINVT01, "flr_int")) - Format2Num(GetDsValue(dsHPINVT01, "flrAct_int"))))
                    End If
                End If
                cls00Connection.UpdateDataZW("UPDATE HPINVT01 SET FinalPL =" & FinalPL & " WHERE STOCK_ID='" & Stockid & "'")

                ' update into table
                Call PUpdateRecordInvt2(MNttl_cost, MNttl_costY, MNttl_cgst, MNttl_commp, MNttl_comms, MNgross_pl, MNbr1_comm, MNbr2_comm, LNgstPct_pur, LNgstPct_sell, LNgst_pur, LNgst_sell, MNgst_pay, Stockid)
            End If

            Exit Sub
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Function GetSoGSTMethod(ByVal stock_id) As String

        Dim paGST As String = "", soGST As String = ""
        Using dsTmp As DataSet = cls00Connection.getDataSetZW("SELECT TOP 1 A.gst_mtd, B.GstType FROM HPINVT01 A LEFT OUTER JOIN HPQuoteDet01 B ON A.QuoteNo=B.QuoteNo And B.GroupType='VEHVALUE' WHERE Stock_ID = '" & cls00Regional.String_Filter(stock_id) & "' ORDER BY B.SEQ")
            If RowCount(dsTmp) > 0 Then
                paGST = GetDsValue(dsTmp, "Gst_MTD")
                soGST = GetDsValue(dsTmp, "GstType")
            End If
        End Using

        If paGST = "GM" OrElse paGST = "G" Then
            If (Not vppIsGSTPayableOnlyCalcForSoNAGM) OrElse (vppIsGSTPayableOnlyCalcForSoNAGM AndAlso soGST = "NA") Then
                Return "GM"
            Else
                Return soGST
            End If
        Else
            Return soGST
        End If
    End Function


    Private Sub pCalculateForBroker1(ByVal STOCK_ID As String, ByVal MNBroker1 As String)
        Try
            Dim CALSQL As String = ""
            Dim DS As New DataSet
            Dim MNBR1_PAID As Decimal = 0

            CALSQL = "SELECT SUM(ISNULL(ttl_paid,0)) AS ttl_paid  FROM hpvcmm01  WHERE stock_id='" & cls00Regional.String_Filter(Trim(STOCK_ID)) & "' AND type='B' AND Salesman='" & MNBroker1 & "' "
            DS = cls00Connection.getDataSet(CALSQL, vpConnStrZW)
            If RowCount(DS) > 0 Then
                MNBR1_PAID = Val(GetDsValue(DS, "ttl_paid"))
                CALSQL = "UPDATE HPINVT01 SET BR1_PAID = " & MNBR1_PAID & " WHERE stock_id='" & cls00Regional.String_Filter(Trim(STOCK_ID)) & "'"
                Call cls00Connection.UpdateDataZW(CALSQL)
                DS.Clear()
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Private Sub pCalculateForBroker2(ByVal STOCK_ID As String, ByVal MNBroker2 As String)
        Try
            Dim CALSQL As String = ""
            Dim DS As New DataSet
            Dim MNBR2_PAID As Decimal = 0

            CALSQL = "SELECT SUM(ISNULL(ttl_paid,0)) AS ttl_paid  FROM hpvcmm01 WHERE stock_id='" & cls00Regional.String_Filter(Trim(STOCK_ID)) & "' AND type='B' AND Salesman='" & MNBroker2 & "' "
            DS = cls00Connection.getDataSet(CALSQL, vpConnStrZW)
            If RowCount(DS) <> 0 Then
                If RowCount(DS) > 0 Then
                    MNBR2_PAID = Val(GetDsValue(DS, "ttl_paid"))
                End If
                CALSQL = "UPDATE HPINVT01 SET BR2_PAID = " & MNBR2_PAID & " WHERE stock_id='" & cls00Regional.String_Filter(Trim(STOCK_ID)) & "'"
                Call cls00Connection.UpdateDataZW(CALSQL)
                DS.Clear()
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Sub


    'finish
    Private Sub PUpdateRecordInvt2(ByVal MNttl_cost As Decimal, ByVal MNttl_costY As Decimal, ByVal MNttl_cgst As Decimal, ByVal MNttl_commp As Decimal, ByVal MNttl_comms As Decimal, ByVal MNgross_pl As Decimal, ByVal MNbr1_comm As Decimal, ByVal MNbr2_comm As Decimal, ByVal LNgstPct_pur As Decimal, ByVal LNgstPct_sell As Decimal, ByVal LNgst_pur As Decimal, ByVal LNgst_sell As Decimal, ByVal MNgst_pay As Decimal, ByVal Stockid As String)
        Try
            Dim MSsql As String = "UPDATE hpinvt01 SET ttl_cost=" & MNttl_cost & ",ttl_costy=" & MNttl_costY & ",ttl_cgst=" & MNttl_cgst & ", ttl_commp=" & MNttl_commp & ",ttl_comms=" & MNttl_comms & ","
            MSsql = MSsql & "gross_pl=" & MNgross_pl & ",br1_comm=" & Math.Round(MNbr1_comm, 2, MidpointRounding.AwayFromZero) & ",br2_comm=" & Math.Round(MNbr2_comm, 2, MidpointRounding.AwayFromZero) & ",gstpct_pur=" & LNgstPct_pur & ",gstpct_sell=" & LNgstPct_sell & ",gst_pur=" & LNgst_pur & ",gst_sell=" & LNgst_sell & ",gst_pay=" & MNgst_pay & " WHERE stock_id='" & cls00Regional.String_Filter(Trim(Stockid)) & "'"
            cls00Connection.UpdateData(MSsql, vpConnStrZW)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    'finish
    Public Sub PRecalculateVIDT(ByVal LSstock_id As String)
        If cls00Regional.StatusCheck("hpinvt01", "RecalculateYN", "Stock_id", LSstock_id, vpConnStrZW) = "N" Then Exit Sub
        Dim LScondition0 As String
        Dim LSconditionSPrice, LSconditionSCoe, LSconditionSParf, LSconditionSInv, LSconditionSTotal As String
        Dim LSconditionPPrice, LSconditionPCoe, LSconditionPParf, LSconditionPInv, LSconditionPTotal As String

        Dim vSqlSPrice, vsqlSCoe, vsqlSParf, vsqlSInv, vsqlSTotal As String
        Dim vSqlPPrice, vsqlPCoe, vsqlPParf, vsqlPInv, vsqlPTotal As String
        Dim vSqlA0, vSqlG0 As String

        LScondition0 = "WHERE Stock_Id = '" & LSstock_id & "'"

        LSconditionSPrice = "WHERE StockID = '" & LSstock_id & "' and TypePS = 'S' and SubClass = 'VEHVALUE'"

        LSconditionSCoe = "WHERE StockID = '" & LSstock_id & "' and TypePS = 'S' and SubClass = 'COESALES'"

        LSconditionSParf = "WHERE StockID = '" & LSstock_id & "' and TypePS = 'S' and SubClass = 'PARFSALES'"

        LSconditionSInv = "WHERE StockID = '" & LSstock_id & "' and SubCode = 'VEIS' and TypePS = 'S' "

        LSconditionSTotal = "WHERE StockID = '" & LSstock_id & "' and TypePS = 'S' "

        LSconditionPPrice = "WHERE StockID = '" & LSstock_id & "' and TypePS = 'P' and SubClass = 'VEHCOST'"

        LSconditionPCoe = "WHERE StockID = '" & LSstock_id & "' and TypePS = 'P' and SubClass = 'COEPURC'"

        LSconditionPParf = "WHERE StockID = '" & LSstock_id & "' and TypePS = 'P' and SubClass = 'PARFPURC'"

        LSconditionPInv = "WHERE StockID = '" & LSstock_id & "' and SubCode = 'VEIP' and TypePS = 'P' "

        LSconditionPTotal = "WHERE StockID = '" & LSstock_id & "' and TypePS = 'P' "

        vSqlA0 = "UPDATE HPVIDT01 SET AMOUNT = 0 WHERE StockID = '" & LSstock_id & "' AND Amount Is Null"
        vSqlA0 = "UPDATE HPVIDT01 SET OAMOUNT = Amount WHERE StockID = '" & LSstock_id & "' AND OAmount Is Null"
        vSqlG0 = "UPDATE HPVIDT01 SET GST_AMT = 0 WHERE StockID = '" & LSstock_id & "' AND GST_AMT Is Null"
        vSqlG0 = "UPDATE HPVIDT01 SET OGST_AMT = GST_AMT WHERE StockID = '" & LSstock_id & "' AND OGST_AMT Is Null"

        vSqlSPrice = "UPDATE HPINVT01 SET SELL_PRICE = (SELECT SUM(OAMOUNT) FROM HPVIDT01 " & LSconditionSPrice & ") " & LScondition0
        vsqlSCoe = "UPDATE HPINVT01 SET COE_SELL = (SELECT SUM(OAMOUNT) FROM HPVIDT01 " & LSconditionSCoe & ") " & LScondition0
        vsqlSParf = "UPDATE HPINVT01 SET PARF_SELL = (SELECT SUM(OAMOUNT) FROM HPVIDT01 " & LSconditionSParf & ") " & LScondition0
        vsqlSInv = "UPDATE HPINVT01 SET SELL_INVAMT = (SELECT SUM(OAMOUNT)+SUM(OGST_AMT) FROM HPVIDT01 " & LSconditionSInv & ") " & LScondition0
        vsqlSTotal = "UPDATE HPINVT01 SET SELL_Total = (SELECT SUM(OAMOUNT)+SUM(OGST_AMT) FROM HPVIDT01 " & LSconditionSTotal & ") " & LScondition0
        vSqlPPrice = "UPDATE HPINVT01 SET Pur_PRICE = (SELECT SUM(AMOUNT) FROM HPVIDT01 " & LSconditionPPrice & ") " & LScondition0
        vsqlPCoe = "UPDATE HPINVT01 SET COE_Pur = (SELECT SUM(AMOUNT) FROM HPVIDT01 " & LSconditionPCoe & ") " & LScondition0
        vsqlPParf = "UPDATE HPINVT01 SET PARF_Pur = (SELECT SUM(AMOUNT) FROM HPVIDT01 " & LSconditionPParf & ") " & LScondition0
        vsqlPInv = "UPDATE HPINVT01 SET Buy_InvAmt = (SELECT SUM(AMOUNT)+SUM(GST_AMT) FROM HPVIDT01 " & LSconditionPInv & ") " & LScondition0
        vsqlPTotal = "UPDATE HPINVT01 SET Pur_Total = (SELECT SUM(AMOUNT)+SUM(GST_AMT) FROM HPVIDT01 " & LSconditionPTotal & ") " & LScondition0

        cls00Connection.UpdateData(vSqlA0, vpConnStrZW)
        cls00Connection.UpdateData(vSqlG0, vpConnStrZW)
        cls00Connection.UpdateData(vSqlSPrice, vpConnStrZW)
        cls00Connection.UpdateData(vsqlSCoe, vpConnStrZW)
        cls00Connection.UpdateData(vsqlSParf, vpConnStrZW)
        cls00Connection.UpdateData(vsqlSInv, vpConnStrZW)
        cls00Connection.UpdateData(vsqlSTotal, vpConnStrZW)
        cls00Connection.UpdateData(vSqlPPrice, vpConnStrZW)
        cls00Connection.UpdateData(vsqlPCoe, vpConnStrZW)
        cls00Connection.UpdateData(vsqlPParf, vpConnStrZW)
        cls00Connection.UpdateData(vsqlPInv, vpConnStrZW)
        cls00Connection.UpdateData(vsqlPTotal, vpConnStrZW)

        cls00Connection.UpdateDataZW("update HPINVT01 set Sell_Price=isnull(salesVehValue,0) from HPINVT01 where sell_price is null and Stock_id='" & cls00Regional.String_Filter(LSstock_id) & "'") ',gst_sell=isnull(salesGST,0)
        cls00Connection.UpdateDataZW("update HPINVT01 set  coe_sell=isnull(salesCOE,0) from HPINVT01 where coe_sell is null and  Stock_id='" & cls00Regional.String_Filter(LSstock_id) & "'") ',gst_sell=isnull(salesGST,0)
        cls00Connection.UpdateDataZW("update HPINVT01 set Parf_sell=isnull(salesPARFSales,0)+isnull(salesARF,0) from HPINVT01 where Parf_sell is null and   Stock_id='" & cls00Regional.String_Filter(LSstock_id) & "'") ',gst_sell=isnull(salesGST,0)
    End Sub
    'finish
    ' *********** Calculate profit/loss
    ' PCalPL("ALL")
    Sub NoUseFunction_PCalPL(ByVal LSpart As String, ByVal MSstock_id As String)
        'ttl_cost,ttl_costy,ttl_cgst,ttl_commp,ttl_comms
        'gross_pl,gst_pay,br1_comm,br2_comm
        Dim MNttl_cost, MNttl_costY, MNttl_cgst As Decimal
        Dim MNttl_commp, MNttl_comms As Decimal
        Dim MNgross_pl, MNgst_pay As Decimal
        Dim LNplgst As Decimal
        Dim MNbr1_comm, MNbr2_comm As Decimal
        Dim LNplshare, LNnet_pl As Decimal
        Dim LNpur_price, LNsell_price, LNflr_int As Decimal
        Dim LNpur_coe, LNpur_parf, LNsell_coe, LNsell_parf As Decimal
        Dim LNbr1_pct, LNbr2_pct As Decimal
        Dim LSgst_mtd As String
        Dim LSBkShare As String
        Dim LNgst_pur, LNgst_sell As Decimal
        Dim GSspare As String
        Dim GNgstPct As Decimal
        Dim MRinvtf, MRcompf, MRtemp, MRtemp2 As New DataSet
        Dim MIdecBroker As Integer
        Dim MSsql As String


        MSsql = "SELECT * FROM hpcomp01" & vpScreenType & ""
        MRcompf = cls00Connection.getDataSetZW(MSsql)
        With MRcompf
            GNgstPct = Val(GetDsValue(MRcompf, "gstpct"))
            GSspare = IIf(GetDsValue(MRcompf, "spare") = "", Space(40), GetDsValue(MRcompf, "spare"))
            MIdecBroker = Val(GetDsValue(MRcompf, "decbroker"))
        End With
        MRcompf.Clear()
        LSBkShare = Mid(GSspare, 15, 1) 'Before/After GST
        ' default is after
        If LSpart = "COST" Or LSpart = "ALL" Then
            MSsql = "SELECT SUM(cvalue+gst_amt) AS ttl_cost," _
                    & "SUM(gst_amt) AS ttl_cgst FROM hpvcos01" _
                    & " WHERE stock_id='" & MSstock_id & "'"
            MRtemp = cls00Connection.getDataSetZW(MSsql)
            With MRtemp
                If RowCount(MRtemp) > 0 Then
                    MNttl_cost = Val(GetDsValue(MRtemp, "ttl_cost"))
                    MNttl_cgst = Val(GetDsValue(MRtemp, "ttl_cgst"))
                End If
            End With
            MRtemp.Clear()

            MSsql = "SELECT SUM(cvalue+gst_amt) AS ttl_costy " _
                    & "FROM hpvcos01 WHERE stock_id='" _
                    & MSstock_id & "' AND cost_yn='Y'"
            MRtemp = cls00Connection.getDataSetZW(MSsql)
            With MRtemp
                If RowCount(MRtemp) > 0 Then
                    MNttl_costY = Val(GetDsValue(MRtemp, "ttl_costy"))
                End If
            End With
            MRtemp.Clear()
        End If

        If LSpart = "VCMM" Or LSpart = "ALL" Then
            MSsql = "SELECT SUM(commission) AS ttl_commp " _
                    & " FROM hpvcmm01" _
                    & " WHERE stock_id='" & MSstock_id & "'" _
                    & " AND type='P'"
            MRtemp2 = cls00Connection.getDataSetZW(MSsql)
            With MRtemp2
                If RowCount(MRtemp2) > 0 Then
                    MNttl_commp = Val(GetDsValue(MRtemp2, "ttl_commp"))
                End If
            End With
            MRtemp2.Clear()

            MSsql = "SELECT SUM(commission) AS ttl_comms " _
                    & " FROM hpvcmm01" _
                    & " WHERE stock_id='" & MSstock_id & "'" _
                    & " AND type<>'P'"
            MRtemp2 = cls00Connection.getDataSetZW(MSsql)
            With MRtemp2
                If RowCount(MRtemp2) > 0 Then
                    MNttl_comms = Val(GetDsValue(MRtemp2, "ttl_comms"))
                End If
            End With
            MRtemp2.Clear()
        End If

        'MRinvtf.Requery
        MSsql = "SELECT * FROM hpinvt01 " _
                & "WHERE stock_id='" & MSstock_id & "'"
        MRinvtf = cls00Connection.getDataSetZW(MSsql)
        With MRinvtf
            LNpur_price = Val(GetDsValue(MRinvtf, "pur_price"))
            LNpur_coe = Val(GetDsValue(MRinvtf, "coe_pur"))
            LNpur_parf = Val(GetDsValue(MRinvtf, "parf_pur"))

            LNsell_price = Val(GetDsValue(MRinvtf, "Sell_Price"))
            LNsell_coe = Val(GetDsValue(MRinvtf, "coe_sell"))
            LNsell_parf = Val(GetDsValue(MRinvtf, "Parf_sell"))

            LNflr_int = Val(GetDsValue(MRinvtf, "flr_int"))
            LSgst_mtd = GetDsValue(MRinvtf, "gst_mtd")
            LNbr1_pct = Val(GetDsValue(MRinvtf, "br1_pct"))
            LNbr2_pct = Val(GetDsValue(MRinvtf, "br2_pct"))
            LNgst_pur = Val(GetDsValue(MRinvtf, "gst_pur"))
            LNgst_sell = Val(GetDsValue(MRinvtf, "gst_sell"))
        End With

        MNgross_pl = 0 : MNgst_pay = 0
        MNbr1_comm = 0 : MNbr2_comm = 0

        MNgross_pl = (LNsell_price + LNsell_coe + LNsell_parf) - (LNpur_price + LNpur_coe + LNpur_parf) - MNttl_cost _
                    - MNttl_commp - MNttl_comms - LNflr_int
        Select Case LSgst_mtd
            Case "G"   ' Gross Margin
                LNplgst = (LNsell_price + LNsell_coe + LNsell_parf) - (LNpur_price + LNpur_coe + LNpur_parf) - MNttl_costY
                MNgst_pay = LNplgst / (100 + GNgstPct) * GNgstPct
                ' no minus
                MNgst_pay = Math.Round(MNgst_pay, 2)
                If MNgst_pay < 0 Then MNgst_pay = 0
                LNgst_pur = 0 : LNgst_sell = 0
            Case "D"
                LNgst_pur = (LNpur_price + LNpur_coe + LNpur_parf) / 2 * GNgstPct / 100
                LNgst_sell = (LNsell_price + LNsell_coe + LNsell_parf) / 2 * GNgstPct / 100
                LNgst_pur = cls05ZWheels.Roud(LNgst_pur, 2)
                LNgst_sell = cls05ZWheels.Roud(LNgst_sell, 2)
                MNgst_pay = LNgst_sell - LNgst_pur
            Case "E"
                LNgst_pur = 0 : LNgst_sell = 0
                MNgst_pay = 0
        End Select

        If LSBkShare = "B" Then
            LNplshare = MNgross_pl
        Else
            LNplshare = MNgross_pl - MNgst_pay
        End If
        MNbr1_comm = LNplshare * LNbr1_pct / 100
        MNbr1_comm = cls05ZWheels.Roud(MNbr1_comm, MIdecBroker)
        MNbr2_comm = LNplshare * LNbr2_pct / 100
        MNbr2_comm = cls05ZWheels.Roud(MNbr2_comm, MIdecBroker)
        LNnet_pl = MNgross_pl - MNgst_pay - MNbr1_comm - MNbr2_comm
        ' update into table

        Call PUpdateRecordInvt2(MSstock_id, LSpart, MNttl_cost, MNttl_costY, MNttl_cgst, MNttl_commp, MNttl_comms,
                    MNgross_pl, MNbr1_comm, MNbr2_comm, LNgst_pur, LNgst_sell, MNgst_pay)

    End Sub
    'finish
    Private Function PUpdateRecordInvt2(ByVal MSstock_id As String, ByVal LSpart As String, ByVal MNttl_cost As Decimal, ByVal MNttl_costY As Decimal, ByVal MNttl_cgst As Decimal, ByVal MNttl_commp As Decimal, ByVal MNttl_comms As Decimal,
                ByVal MNgross_pl As Decimal, ByVal MNbr1_comm As Decimal, ByVal MNbr2_comm As Decimal, ByVal LNgst_pur As Decimal, ByVal LNgst_sell As Decimal, ByVal MNgst_pay As Decimal) As Boolean
        Dim MSsql As String
        MSsql = "UPDATE hpinvt01 SET "
        If LSpart = "COST" Or LSpart = "ALL" Then
            MSsql = MSsql & "ttl_cost=" & MNttl_cost & ",ttl_costy=" & MNttl_costY & ",ttl_cgst=" & MNttl_cgst & ","
        End If
        If LSpart = "VCMM" Or LSpart = "ALL" Then
            MSsql = MSsql & "ttl_commp=" & MNttl_commp & ",ttl_comms=" & MNttl_comms & ","
        End If
        MSsql = MSsql & "gross_pl=" & MNgross_pl & ",br1_comm=" & Math.Round(MNbr1_comm, 2) & ",br2_comm=" & Math.Round(MNbr2_comm, 2) & ",gst_pur=" & LNgst_pur & ",gst_sell=" & LNgst_sell & ",gst_pay=" & MNgst_pay & " WHERE stock_id='" & MSstock_id & "'"
        PUpdateRecordInvt2 = True
    End Function
    Public Function pVT_Update_GeneratePayable(ByVal pCode As String, Optional pPeriod As String = "") As Boolean
        Return pVT_Update_GeneratePayable(pCode, pPeriod, False)
    End Function

    Public Function pVT_Update_GeneratePayable(ByVal pCode As String, Optional pPeriod As String = "", Optional ByVal OffsetVEPU As Boolean = False) As Boolean
        pVT_Update_GeneratePayable = False
        Dim DsTemp As New DataSet
        DsTemp = cls00Connection.getDataSetZW("SELECT  distinct D.Addr1,D.Addr2,D.Addr3,D.Phone4,D.Phone1,D.BCountry,a.code,C.NAME,B.MODEL,B.MAKE,B.year,B.Engine_No,B.Chasis_No,b.new_used, A.* FROM HPINVT01 A LEFT OUTER JOIN " & vpSqlDatabaseZW88 & ".dbo.HPVEHI88 B ON A.Reg_no = B.Reg_no AND A.Rev = B.Rev LEFT OUTER JOIN " & vpSqlDatabaseZW88 & ".dbo.hphire88 c ON (A.Buyer_IC = C.ic_no  ) LEFT OUTER JOIN " & vpSqlDatabaseZW88 & ".dbo.hphire88 D ON (A.Seller_IC = D.IC_NO) where A.code=" & pCode)
        Dim ds As New DataSet
        Dim ContactType As String = "", CustCode As String = "", CustName As String = "", VOUCHERNUMBER As String
        Dim intSqlCode As Integer, intSqlCodeDetail As Integer, VenderInVoice As String
        Dim RefType As String, CostCode As String, ItemCode As String, ItemSubCode As String, UNITPRICE As Decimal, Description As String, APDetDescription = "", Gst_Amt As Decimal, OGst_Amt As Decimal
        Dim ValueAmt, OrgValue, GstAmt, ExchangeRate As Decimal, OrgCurrency As String
        ExchangeRate = Val(GetDsValue(DsTemp, "PaExchangeRate"))
        OrgCurrency = GetDsValue(DsTemp, "PaOrigCurrency")
        'Creditor
        intSqlCode = cls02Payable.InitSqlCode("m02Payable", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
        If intSqlCode <> 0 Then
            If DBSetNull2Zero("m02Payable", "code", intSqlCode) = False Then MsgBox("SET DB NULL TO 0 ERROR!")

            If GetDsValue(DsTemp, "Pur_Inv") <> "" Then
                VOUCHERNUMBER = GetDsValue(DsTemp, "Pur_Inv")
            Else
                VOUCHERNUMBER = pGen_Inv_No(pPeriod, "P", IIf(GetDsValue(DsTemp, "new_used") = "U", False, True))
            End If

            Dim Dscheck As New DataSet
            Dscheck = cls00Connection.getDataSet("select * from m02Payable where VoucherNumber='" & cls00Regional.String_Filter(VOUCHERNUMBER) & "'")
            If RowCount(Dscheck) >= 1 Then
                MsgBox("Payable Voucher '" & VOUCHERNUMBER & "' Already Exists.")
                pVT_Update_GeneratePayable = False
                Exit Function
            End If


            CustCode = GetDsValue(DsTemp, "Seller_ic")
            ds = cls00Connection.getDataSetZW88("select SQLCODE,name,LOCAL from hphire88 where ic_no='" & cls00Regional.String_Filter(CustCode) & "'")
            ContactType = IIf(UCase(GetDsValue(ds, "LOCAL")) = "C", "COMPANY", "PERSON")
            CustName = GetDsValue(ds, "NAME")
            Call cls05GD.PostZA_NameComp(GetDsValue(ds, "SQLCODE"))

            VenderInVoice = GetDsValue(DsTemp, "Pur_Inv")
            If vppIsPAIncludePurRefInComments Then
                Description = "Pur Ref: " & GetDsValue(DsTemp, "Pur_Ref") & " " & "VEHICLE TRADE: PURCHASE CREDITOR CONTRA DOCUMENT"
            Else
                Description = "VEHICLE TRADE: PURCHASE CREDITOR CONTRA DOCUMENT"
            End If

            ' below function change to under m05VEHPURAGR_PostAC, so means before general AP, should be pass correct calendarPeriod
            Dim calendarPeriod As String = ""
            Dim saleDate As String = ""
            If IsDate(GetDsValue(DsTemp, "Pur_invdt")) Then
                calendarPeriod = cls00Regional.Period_Calendar(GetDsValue(DsTemp, "Pur_invdt"))
                saleDate = GetDsValue(DsTemp, "Pur_invdt")
            ElseIf GetDsValue(DsTemp, "Pur_invdt") = "" Then
                If GSPurchaseInvDtDefaultAsPurchaseDate Then
                    calendarPeriod = cls00Regional.Period_Calendar(GetDsValue(DsTemp, "Pur_DT"))
                    saleDate = GetDsValue(DsTemp, "Pur_DT")
                End If
            End If

            If saleDate = "" Then
                If IsDate(GetDsValue(DsTemp, "Pur_deldt")) Then
                    calendarPeriod = cls00Regional.Period_Calendar(GetDsValue(DsTemp, "Pur_deldt"))
                    saleDate = GetDsValue(DsTemp, "Pur_deldt")
                Else
                    calendarPeriod = cls00Regional.Period_Calendar(Today)
                    saleDate = CDate(Format(Now(), "dd/MM/yyyy")).ToString
                End If
            End If

            'HEADER
            Dim AP_header_ledgerCode = vppZVTPaLedgerContra 'vppZVTPaLedgerAP
            If vppStatementFromAccount = True Then
                AP_header_ledgerCode = vppZVTPaLedgerAP
                If vppIsPAIncludePurRefInComments Then
                    Description = "Pur Ref: " & GetDsValue(DsTemp, "Pur_Ref") & " " & "VEHICLE TRADE: PURCHASE CREDITOR DOCUMENT " & GetDsValue(DsTemp, "Reg_No") & "-" & GetDsValue(DsTemp, "Rev") & " STOCK ID:" & GetDsValue(DsTemp, "Stock_ID") & " MAKE:" & GetDsValue(DsTemp, "MAKE") & " MODEL:" & GetDsValue(DsTemp, "MODEL")
                    APDetDescription = Description
                Else
                    Description = "VEHICLE TRADE: PURCHASE CREDITOR DOCUMENT " & GetDsValue(DsTemp, "Reg_No") & "-" & GetDsValue(DsTemp, "Rev")
                End If
            End If
            If cls02Payable.pPayableHeader_InsertRecords(VOUCHERNUMBER, calendarPeriod, "", saleDate, saleDate, "", ContactType, CustCode, CustName, "", 0, "", "", GetDsValue(DsTemp, "VenInv"), GetDsValue(DsTemp, "STOCK_ID"), "", 0, vppCurrAp, 1, "", Description, vpStaffId, vpStaffId, AP_header_ledgerCode, "", "10", 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, "", "", 0, 0, 0, 0, "N", "", "", "", "", GetDsValue(DsTemp, "Addr2"), GetDsValue(DsTemp, "Addr3"), "", "", "", GetDsValue(DsTemp, "BCountry"), GetDsValue(DsTemp, "Phone4") & IIf(GetDsValue(DsTemp, "Phone4") & GetDsValue(DsTemp, "Phone1") = "", "", "/") & GetDsValue(DsTemp, "Phone1"), "", "", "", intSqlCode, GetDsValue(DsTemp, "Addr1"), False) = False Then
                MsgBox("Generate PAYABLE Header Error!")
            End If
            cls00Connection.UpdateData("update m02payable set WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(Windows.Forms.SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(Windows.Forms.SystemInformation.ComputerName, 25)) & "', source='ZWPA' , SOURCEREF='" & GetDsValue(DsTemp, "STOCK_ID") & "' ,SOURCESQLID='" & GetDsValue(DsTemp, "CODE") & "'  WHERE CODE=" & intSqlCode)

            Dim dshpvidt01 As New DataSet
            dshpvidt01 = cls00Connection.getDataSetZW("SELECT * FROM hpvidt01 WHERE  TYPEPS='P' AND stockid='" & cls00Regional.String_Filter(GetDsValue(DsTemp, "STOCK_ID")) & "' AND (SOURCE IS NULL OR SOURCE='')  AND SOURCEREF='ZWPA:' + LTRIM(RTRIM(STOCKID))  ORDER BY entry_no")
            If RowCount(dshpvidt01) > 0 Then
                intSqlCodeDetail = 0
                If Not vppStatementFromAccount Then ' statementFromAccount is true, did not generate DIST Details record
                    '   AP Veh Creditor  NETT DUE OUT DETAIL
                    intSqlCodeDetail = cls02Payable.InitSqlCode("m02PayableDet", "RefType", "StaffId", vpStaffId, vpConnStr)
                End If

                If intSqlCodeDetail <> 0 Then
                    If DBSetNull2Zero("m02PayableDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
                    RefType = "ZWPA:" & GetDsValue(DsTemp, "STOCK_ID")
                    ItemCode = GetDsValue(dshpvidt01, "COSTTYPE")
                    CostCode = GetDsValue(DsTemp, "Reg_no") & " - " & GetDsValue(DsTemp, "Rev")
                    ItemSubCode = GetDsValue(dshpvidt01, "SubClass") ' 
                    Gst_Amt = Format2Value(GetDsValue(dshpvidt01, "Gst_Amt"))
                    OGst_Amt = Format2Value(GetDsValue(dshpvidt01, "OGst_Amt"))
                    UNITPRICE = -1 * (Val(GetDsValue(DsTemp, "paCOSTVALUE")) + Val(GetDsValue(DsTemp, "paGST")))

                    'Don't have this field 
                    Description = "VEHICLE TRADE: PURCHASE CREDITOR CONTRA "
                    If cls02Payable.pPayableDetails_InsertRecords(VOUCHERNUMBER, "", "", "", "DIST", vppZVTPaLedgerAP, "", RefType, "NA", 0, 1, vppCurrAp, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, 0, 0, UNITPRICE, UNITPRICE, 0, 0, Description, "", "", "", "", "", CostCode, ItemCode, "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", "", "", "", "", "", vpStaffId, Now, Now, vpStaffId, "", ItemSubCode, intSqlCodeDetail, OGst_Amt, Gst_Amt) = False Then
                        MsgBox("Generate PAYABLE Detail Error!")
                    End If
                End If

                For i = 0 To RowCount(dshpvidt01) - 1
                    '   AP Veh PA Details DETAIL
                    intSqlCodeDetail = cls02Payable.InitSqlCode("m02PayableDet", "RefType", "StaffId", vpStaffId, vpConnStr)
                    If intSqlCodeDetail <> 0 Then
                        If DBSetNull2Zero("m02PayableDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
                        RefType = "ZWPA:" & GetDsValue(DsTemp, "STOCK_ID")
                        ItemCode = GetDsValue(dshpvidt01, "COSTTYPE", i)
                        CostCode = GetDsValue(DsTemp, "Reg_no") & " - " & GetDsValue(DsTemp, "Rev")
                        ItemSubCode = GetDsValue(dshpvidt01, "SubClass", i) 'Don't have this fi
                        Description = APDetDescription
                        ValueAmt = Val(GetDsValue(dshpvidt01, "Amount", i))
                        OrgValue = Val(GetDsValue(dshpvidt01, "OAmount", i))
                        GstAmt = Val(GetDsValue(dshpvidt01, "GST_AMT", i))
                        If cls02Payable.pPayableDetails_InsertRecords(VOUCHERNUMBER, "", "", "", "VEIP", GetDsValue(dshpvidt01, "LEDGERCODE", i), GetDsValue(dshpvidt01, "SubLedgerCode", i), RefType, GetDsValue(dshpvidt01, "gst_type", i), 0, ExchangeRate, OrgCurrency, 1, "", OrgValue, ValueAmt, 0, ValueAmt, GstAmt, GstAmt, OrgValue, ValueAmt, OrgValue + GstAmt, ValueAmt + GstAmt, Description, "", "", "", "", "", CostCode, ItemCode, "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", "", "", "", "", "", vpStaffId, Now, Now, vpStaffId, "", ItemSubCode, intSqlCodeDetail, OGst_Amt, Gst_Amt) = False Then
                            MsgBox("Generate PAYABLE Detail Error!")
                        End If
                    End If
                Next i
            End If
            If OffsetVEPU = True Then
                pGenerateOffsetVEPUOnPayable(DsTemp, VOUCHERNUMBER)
            End If
            Call cls02GL.UpdateHeader(VOUCHERNUMBER, "APIN")
            Call cls05MI.pUpdateAP(VOUCHERNUMBER, "U")
            cls00Connection.UpdateDataZW("UPDATE HPINVT01 SET Pur_Inv='" & VOUCHERNUMBER & "'  WHERE CODE=" & pCode)

            If GetDsValue(DsTemp, "Pur_invdt") = "" Then
                If GSPurchaseInvDtDefaultAsPurchaseDate Then
                    cls00Connection.UpdateDataZW("UPDATE HPINVT01 SET Pur_invdt = " & cls00Regional.String_SQLDate(GetDsValue(DsTemp, "PUR_DT")) & "  WHERE (Pur_invdt is null or Pur_invdt='') and CODE=" & pCode)
                Else
                    cls00Connection.UpdateDataZW("UPDATE HPINVT01 SET Pur_invdt = " & cls00Regional.String_SQLDate(GetDsValue(DsTemp, "PUR_DELDT")) & "  WHERE (Pur_invdt is null or Pur_invdt='') and CODE=" & pCode)
                End If
            End If
        End If

        ds.Clear() : ds.Dispose()
        DsTemp.Clear() : DsTemp.Dispose()
        pVT_Update_GeneratePayable = True
    End Function
    'finish
    Public Function pVT_Update_CheckError(ByVal pStockid As String) As Boolean '[CHENGWENKAI]ST201306-126 1630 25062013
        pVT_Update_CheckError = True
        'SET TO ''
        cls00Connection.UpdateDataZW("update HPINVT01 set PE='' WHERE STOCK_ID='" & cls00Regional.String_Filter(pStockid) & "' ")
        cls00Connection.UpdateDataZW("update hpvidt01 set CE=''  WHERE TYPEPS='P' AND stockid='" & cls00Regional.String_Filter(pStockid) & "' AND (SOURCE IS NULL OR SOURCE='')  AND SOURCEREF='ZWPA:' + LTRIM(RTRIM(STOCKID)) ")
        'CHECK EVERY ONE
        Dim dshpvidt01 As New DataSet
        dshpvidt01 = cls00Connection.getDataSetZW("SELECT LEDGERCODE,SubLedgerCode,[UNIQUE] FROM hpvidt01 WHERE  TYPEPS='P' AND stockid='" & cls00Regional.String_Filter(pStockid) & "' AND (SOURCE IS NULL OR SOURCE='')  AND SOURCEREF='ZWPA:' + LTRIM(RTRIM(STOCKID))  ORDER BY entry_no")
        If RowCount(dshpvidt01) > 0 Then
            For I = 0 To RowCount(dshpvidt01) - 1
                If cls02GL.LedgerCode_Exist(GetDsValue(dshpvidt01, "LEDGERCODE", I), GetDsValue(dshpvidt01, "SubLedgerCode", I), True) = False Or (GetDsValue(dshpvidt01, "LEDGERCODE", I) = "" And GetDsValue(dshpvidt01, "SubLedgerCode", I) = "") Then
                    cls00Connection.UpdateDataZW("update hpvidt01 set CE='DL'  WHERE [UNIQUE]='" & GetDsValue(dshpvidt01, "UNIQUE", I) & "' ")
                    cls00Connection.UpdateDataZW("update HPINVT01 set PE='DL' WHERE STOCK_ID='" & cls00Regional.String_Filter(pStockid) & "' ")
                    pVT_Update_CheckError = False
                End If
            Next
        End If
        dshpvidt01.Clear()
        dshpvidt01.Dispose()
    End Function

    Public Function pVT_Reverse_DeletePayable(ByVal pCode As String) As Boolean
        pVT_Reverse_DeletePayable = False
        Dim DsTemp As New DataSet
        DsTemp = cls00Connection.getDataSetZW("SELECT  distinct a.code,C.NAME,B.MODEL,B.MAKE,B.year,B.Engine_No,B.Chasis_No,b.new_used, A.* FROM HPINVT01 A LEFT OUTER JOIN " & vpSqlDatabaseZW88 & ".dbo.HPVEHI88 B ON A.Reg_no = B.Reg_no AND A.Rev = B.Rev LEFT OUTER JOIN " & vpSqlDatabaseZW88 & ".dbo.hphire88 c ON (A.Buyer_IC = C.ic_no  ) LEFT OUTER JOIN " & vpSqlDatabaseZW88 & ".dbo.hphire88 D ON (A.Seller_IC = D.IC_NO) where A.code=" & pCode)
        If RowCount(DsTemp) <= 0 Then Exit Function
        Dim ds As New DataSet
        'check
        ds = cls00Connection.getDataSet("select * from m02payable where source='ZWPA' and SOURCESQLID='" & GetDsValue(DsTemp, "CODE") & "' and  GLSTATUS<>'O'  ")
        If RowCount(ds) > 0 Then
            MsgBox("Reverse Not Allowed ! Document : " & GetDsValue(ds, "vouchernumber") & " is already GOGL !", vbCritical)
            Exit Function
        End If
        ds.Clear()
        'delete
        ds = cls00Connection.getDataSet("select * from m02payable where source='ZWPA' and SOURCESQLID='" & GetDsValue(DsTemp, "CODE") & "'   ")
        For i = 0 To RowCount(ds) - 1
            cls00Connection.UpdateData("delete from m02payabledet where vouchernumber='" & cls00Regional.String_Filter(GetDsValue(ds, "vouchernumber", i)) & "'", vpRecordsAffected, vpConnStr)
            cls00Connection.UpdateData("delete from m02payable where vouchernumber='" & cls00Regional.String_Filter(GetDsValue(ds, "vouchernumber", i)) & "'", vpRecordsAffected, vpConnStr)
        Next i
        ds.Clear()

        ds.Clear() : ds.Dispose()
        DsTemp.Clear() : DsTemp.Dispose()
        pVT_Reverse_DeletePayable = True
    End Function

    Public Function m05SalesPurTemplateMaster_TemplateCodeExit(ByVal vTemplateCode As String) As Boolean
        m05SalesPurTemplateMaster_TemplateCodeExit = False
        Dim ds As New DataSet
        ds = cls00Connection.getDataSetZW88("Select * from HPTRTM88 where TemplateCode = '" & cls00Regional.String_Filter(vTemplateCode) & "'")
        If RowCount(ds) > 0 Then
            m05SalesPurTemplateMaster_TemplateCodeExit = True
        Else
            m05SalesPurTemplateMaster_TemplateCodeExit = False
        End If
        ds.Clear()
        ds.Dispose()
    End Function

#Region "HP"
    'finish
    ' Only from ZMI to ZHP, so this part is commented
    Public Function pCalDueDate(ByVal mStartDate As Date, ByVal mNoInst As Integer, ByVal mInstDay As Integer, ByVal mAdvance As String) As Date
        On Error GoTo errHandler
        Dim dd As Date
        Dim di As Integer

        If mAdvance = "T" Then mNoInst = mNoInst - 1
        dd = DateAdd("m", mNoInst, mStartDate)
        ' find out the last day of the month(dd)
        dd = DateAdd("m", 1, dd)
        dd = DateAdd(DateInterval.Day, -1, CDate(Format("1" & "/" & Trim(Str(Month(dd))) & "/" & Trim(Str(Year(dd))), "dd/mm/yyyy")))
        di = Day(dd)
        ' -----------------------
        di = IIf(mInstDay <= di And mInstDay > 0, mInstDay, di)
        pCalDueDate = CDate(Format(di & "/" & Month(dd) _
               & "/" & Year(dd), "dd/mm/yyyy"))

        Exit Function
errHandler:
        MsgBox(Err.Number & "  " & Err.Description, , "Function-pCalDueDate")
        pCalDueDate = mStartDate
    End Function
    'finish
    Public Sub pCalDueDateUpdate(ByVal hp_Ac As String)
        Dim rs As New DataSet
        rs = cls00Connection.getDataSet("SELECT ADV_PMT,ac_status,hp_ac,agmt_dt,no_ins,ins_day  FROM hpmast01 where hp_ac='" & cls00Regional.String_Filter(hp_Ac) & "'", vpConnStrZW)
        If RowCount(rs) > 0 Then
            Dim mStartDate As Date, DueDate As Date, mAdvance As String
            mAdvance = IIf(GetDsValue(rs, "ADV_PMT") = "Y", "T", "F")
            If IsDate(GetDsValue(rs, "Agmt_Dt")) Then
                mStartDate = CDate(GetDsValue(rs, "Agmt_Dt"))
                DueDate = pCalDueDate(mStartDate, Val(GetDsValue(rs, "no_ins")), Val(GetDsValue(rs, "ins_day")), mAdvance)
                cls00Connection.UpdateData("update hpmast01 set nxt_insdt=convert(datetime,'" & DueDate & "',103) where hp_ac='" & cls00Regional.String_Filter(hp_Ac) & "'", vpConnStrZW)
            End If
        End If
        rs.Clear()
        rs.Dispose()
    End Sub

#End Region

    Dim vTaxBaseFactor As Decimal
    Dim vTaxRatePct As Decimal

    Public Sub getTaxBaseFactor(ByVal vGstType As String)
        If vGstType = "" Then
            vTaxBaseFactor = 1.0
            vTaxRatePct = 0.0
            Exit Sub
        End If
        Try
            vTaxBaseFactor = 1.0
            Dim strSql As String

            vpSearchItem1 = vGstType
            vpSearchItem2 = "ARIN"

            Dim vSqlDataSet = New DataSet
            vpError = True

            strSql = "SELECT TaxBaseFactor,TaxRatePct FROM m01TaxType WHERE 1=1 "

            If vpSearchItem1 <> "" Then strSql = strSql & " AND TaxType LIKE '" & vpSearchItem1 & "%' "
            If vpSearchItem2 <> "" Then strSql = strSql & " AND " & vpSearchItem2 & " = 1 "

            strSql = strSql & " ORDER BY Seq "
            vSqlDataSet = cls00Connection.getDataSet(strSql, vpConnStr)

            With vSqlDataSet
                If .Tables(0).Rows.Count = 1 Then
                    vTaxBaseFactor = cls00Regional.Number_Dbl(.Tables(0).Rows(0)(0))
                    vTaxRatePct = cls00Regional.Number_Dbl(.Tables(0).Rows(0)(1))
                End If
            End With
        Catch ex As Exception
            MsgBox("<z05VT.getTaxBaseFactor> " & ex.Message)
        End Try
    End Sub

    Public Function pVehiQuoteCompute(ByVal QuoteNo As String, ByVal CalType As String) As Boolean
        pVehiQuoteCompute = False
        If QuoteNo = "" Then Exit Function
        If CalType = "" Then Exit Function
        Dim DS As New DataSet, DsDet As New DataSet
        DS = cls00Connection.getDataSetZW("SELECT * FROM HpQuote01 where quoteno='" & cls00Regional.String_Filter(QuoteNo) & "'")
        DsDet = cls00Connection.getDataSetZW("SELECT * FROM HpQuoteDet01 where quoteno='" & cls00Regional.String_Filter(QuoteNo) & "'")

        'Sell_Price FINAL PRICE
        cls00Connection.UpdateDataZW("update HpQuote01 set Sell_Price=isnull(retail_price ,0)-isnull(discount ,0)+isnull(FinalAdjustment ,0)   where quoteno='" & cls00Regional.String_Filter(QuoteNo) & "'")

        'LOAN FINANCE
        Dim DsLoanFinance As New DataSet
        Dim LoanPeriod As Decimal = 0, LoanTotalPay As Decimal = 0, LoanMonthinst As Decimal = 0, LoanLastInst As Decimal = 0, LoanYears As Decimal = 0
        DsLoanFinance = cls00Connection.getDataSetZW("SELECT * FROM HpQuote01 where quoteno='" & cls00Regional.String_Filter(QuoteNo) & "'")
        LoanPeriod = Val(GetDsValue(DsLoanFinance, "LoanPeriod"))
        LoanYears = Val(GetDsValue(DsLoanFinance, "LoanPeriod")) / 12
        LoanTotalPay = Val(GetDsValue(DsLoanFinance, "Sell_FinLoan")) + cls05ZWheels.Roud(Val(GetDsValue(DsLoanFinance, "Sell_FinLoan")) * Val(GetDsValue(DsLoanFinance, "LoanRate")) * LoanYears / 100, 2)
        If LoanPeriod = 0 Then
            LoanMonthinst = 0
        Else
            LoanMonthinst = LoanTotalPay / LoanPeriod
        End If

        LoanLastInst = LoanTotalPay - (LoanMonthinst * (LoanPeriod - 1))
        cls00Connection.UpdateDataZW("update HpQuote01 set LoanYears=" & LoanYears & ",LoanTotalPay=" & LoanTotalPay & "  where quoteno='" & cls00Regional.String_Filter(QuoteNo) & "'")
        DsLoanFinance.Clear()
        DsLoanFinance.Dispose()

        If CalType = "1" Or CalType = "ALL" Then
            Dim DSINCLUDE As New DataSet
            DSINCLUDE = cls00Connection.getDataSetZW("SELECT * FROM HpQuoteDet01 WHERE QuoteNo = '" & cls00Regional.String_Filter(QuoteNo) & "' and GroupType='INCLUDE'")
            If RowCount(DSINCLUDE) > 0 Then
                For X = 0 To RowCount(DSINCLUDE) - 1
                    Dim VALUE As Decimal = 0, GSTAMT As Decimal = 0, TOTAL As Decimal = 0

                    getTaxBaseFactor(GetDsValue(DSINCLUDE, "GstType", X))
                    vTaxRatePct = vTaxRatePct * vTaxBaseFactor
                    GSTAMT = Math.Round(Val(GetDsValue(DSINCLUDE, "TOTAL", X)) * (vTaxRatePct / (100 + vTaxRatePct)) + 0.000001, 2)

                    VALUE = Val(GetDsValue(DSINCLUDE, "TOTAL", X)) - GSTAMT
                    cls00Connection.UpdateDataZW("update HpQuoteDet01 set gstamt=" & GSTAMT & ",value=" & VALUE & " where quoteno='" & cls00Regional.String_Filter(QuoteNo) & "' and CODE=" & Val(GetDsValue(DSINCLUDE, "CODE", X)) & "")
                Next X
            End If
            DSINCLUDE.Clear()
            DSINCLUDE.Dispose()
        End If

        If CalType = "2" Or CalType = "ALL" Then
            Dim DSADDITION As New DataSet
            DSADDITION = cls00Connection.getDataSetZW("SELECT * FROM HpQuoteDet01 WHERE QuoteNo = '" & cls00Regional.String_Filter(QuoteNo) & "' and GroupType='ADDITION'")
            If RowCount(DSADDITION) > 0 Then
                For X = 0 To RowCount(DSADDITION) - 1
                    Dim VALUE As Decimal = 0, GSTAMT As Decimal = 0, TOTAL As Decimal = 0

                    getTaxBaseFactor(GetDsValue(DSADDITION, "GstType", X))
                    vTaxRatePct = vTaxRatePct * vTaxBaseFactor
                    GSTAMT = Math.Round(Val(GetDsValue(DSADDITION, "TOTAL", X)) * (vTaxRatePct / (100 + vTaxRatePct)) + 0.000001, 2)
                    VALUE = Val(GetDsValue(DSADDITION, "TOTAL", X)) - GSTAMT

                    cls00Connection.UpdateDataZW("update HpQuoteDet01 set gstamt=" & GSTAMT & ",value=" & VALUE & " where quoteno='" & cls00Regional.String_Filter(QuoteNo) & "' and CODE=" & Val(GetDsValue(DSADDITION, "CODE", X)) & "")
                Next X
            End If
            DSADDITION.Clear()
            DSADDITION.Dispose()
        End If

        If CalType = "3" Or CalType = "ALL" Then
            cls00Connection.UpdateDataZW("DELETE FROM HpQuoteDet01 where quoteno='" & cls00Regional.String_Filter(QuoteNo) & "' and GroupType='FINLOAN' ")
            Dim DSQUOTE As New DataSet
            DSQUOTE = cls00Connection.getDataSetZW("SELECT * FROM HpQuote01 where quoteno='" & cls00Regional.String_Filter(QuoteNo) & "'")
            Dim TOTAL As Decimal = 0, GSTAMT As Decimal = 0, VALUE As Decimal = 0, DESC As String = "", GSTTYPE As String = ""
            Dim DSSUBCLASS As New DataSet
            DSSUBCLASS = cls00Connection.getDataSetZW88("SELECT * FROM HPSBCL88 WHERE SUBCLASS='FINLOAN' ")
            If RowCount(DSSUBCLASS) > 0 Then
                DESC = GetDsValue(DSSUBCLASS, "DESCRIPTION")
                GSTTYPE = GetDsValue(DSSUBCLASS, "GSTTYPE")
                TOTAL = Val(GetDsValue(DSQUOTE, "Sell_FinLoan"))
                If UCase(GetDsValue(DSSUBCLASS, "ACTION")) = "ADD" Then
                    TOTAL = TOTAL
                ElseIf UCase(GetDsValue(DSSUBCLASS, "ACTION")) = "SUBTRACT" Then
                    TOTAL = -TOTAL
                End If

                getTaxBaseFactor(GetDsValue(DSSUBCLASS, "GstType"))
                vTaxRatePct = vTaxRatePct * vTaxBaseFactor
                GSTAMT = Math.Round(Val(TOTAL) * (vTaxRatePct / (100 + vTaxRatePct)) + 0.000001, 2)

                VALUE = TOTAL - GSTAMT
                cls00Connection.getDataSetZW("INSERT INTO HpQuoteDet01 (QuoteNo,GroupType,Seq,Description,SubClass,value,GstType,GstAmt,Total,ENTRYSTAFF,ENTRYDATE,LASTADDEDITSTAFF,LASTADDEDITDATE,ACTION,LEDGERCODE,subledgercode) VALUES('" & cls00Regional.String_Filter(QuoteNo) & "','FINLOAN','410','" & cls00Regional.String_Filter(DESC) & "','FINLOAN'," & VALUE & ",'" & GSTTYPE & "'," & GSTAMT & "," & TOTAL & ",'" & vpStaffId & "',CONVERT(DATETIME,'" & Now & "',103),'" & vpStaffId & "',CONVERT(DATETIME,'" & Now & "',103),'" & GetDsValue(DSSUBCLASS, "ACTION") & "','" & GetDsValue(DSSUBCLASS, "SOLedgerCode") & "','" & GetDsValue(DSSUBCLASS, "SOSubLedgerCode") & "')")
            End If

            DSSUBCLASS.Clear()
            DSSUBCLASS = cls00Connection.getDataSetZW88("SELECT * FROM HPSBCL88 WHERE SUBCLASS='FINADVINST' ")
            If RowCount(DSSUBCLASS) > 0 Then
                DESC = GetDsValue(DSSUBCLASS, "DESCRIPTION")
                GSTTYPE = GetDsValue(DSSUBCLASS, "GSTTYPE")
                If (GetDsValue(DSQUOTE, "InstallmentType") = "FRONT") Then
                    Dim First_int As Decimal
                    First_int = Val(GetDsValue(DSQUOTE, "LoanTotalPay")) - Val(GetDsValue(DSQUOTE, "LoanMonthinst")) * (Val(GetDsValue(DSQUOTE, "LoanPeriod") - 1))
                    TOTAL = First_int
                Else
                    TOTAL = Val(GetDsValue(DSQUOTE, "LoanMonthinst"))
                End If

                If UCase(GetDsValue(DSSUBCLASS, "ACTION")) = "ADD" Then
                    TOTAL = TOTAL
                ElseIf UCase(GetDsValue(DSSUBCLASS, "ACTION")) = "SUBTRACT" Then
                    TOTAL = -TOTAL
                End If

                getTaxBaseFactor(GetDsValue(DSSUBCLASS, "GstType"))
                vTaxRatePct = vTaxRatePct * vTaxBaseFactor
                GSTAMT = Math.Round(Val(TOTAL) * (vTaxRatePct / (100 + vTaxRatePct)) + 0.000001, 2)
                VALUE = TOTAL - GSTAMT
                cls00Connection.getDataSetZW("INSERT INTO HpQuoteDet01 (QuoteNo,GroupType,Seq,Description,SubClass,value,GstType,GstAmt,Total,ENTRYSTAFF,ENTRYDATE,LASTADDEDITSTAFF,LASTADDEDITDATE,ACTION,LEDGERCODE,subledgercode) VALUES('" & cls00Regional.String_Filter(QuoteNo) & "','FINLOAN','420','" & cls00Regional.String_Filter(DESC) & "','FINADVINST'," & VALUE & ",'" & GSTTYPE & "'," & GSTAMT & "," & TOTAL & ",'" & vpStaffId & "',CONVERT(DATETIME,'" & Now & "',103),'" & vpStaffId & "',CONVERT(DATETIME,'" & Now & "',103),'" & GetDsValue(DSSUBCLASS, "ACTION") & "','" & GetDsValue(DSSUBCLASS, "SOLedgerCode") & "','" & GetDsValue(DSSUBCLASS, "SOSubLedgerCode") & "')")
            End If
            DSSUBCLASS.Clear()
            DSSUBCLASS.Dispose()

            '*** if Possible Loan = 0, then No 410, if Monthly = 0, then no 420
            If Val(GetDsValue(DSQUOTE, "Sell_FinLoan")) = 0 Then
                cls00Connection.UpdateDataZW("DELETE FROM HpQuoteDet01 where quoteno='" & cls00Regional.String_Filter(QuoteNo) & "' and GroupType='FINLOAN' AND SEQ='410' ")
            End If
            If Val(GetDsValue(DSQUOTE, "LoanMonthinst")) = 0 Then
                cls00Connection.UpdateDataZW("DELETE FROM HpQuoteDet01 where quoteno='" & cls00Regional.String_Filter(QuoteNo) & "' and GroupType='FINLOAN' AND SEQ='420' ")
            End If
            If DBNull2False(GetDsValue(DSQUOTE, "AdvanceYN")) <> True Then
                cls00Connection.UpdateDataZW("DELETE FROM HpQuoteDet01 where quoteno='" & cls00Regional.String_Filter(QuoteNo) & "' and GroupType='FINLOAN' AND SEQ='420' ")
            End If

            DSQUOTE.Clear()
            DSQUOTE.Dispose()
        End If

        If CalType = "4" Or CalType = "ALL" Then
            cls00Connection.UpdateDataZW("DELETE FROM HpQuoteDet01 where quoteno='" & cls00Regional.String_Filter(QuoteNo) & "' and GroupType='TRADEIN' ")

            Dim DSQUOTE As New DataSet
            DSQUOTE = cls00Connection.getDataSetZW("SELECT * FROM HpQuote01 where quoteno='" & cls00Regional.String_Filter(QuoteNo) & "'")
            Dim TOTAL As Decimal = 0, GSTAMT As Decimal = 0, VALUE As Decimal = 0, DESC As String = "", GSTTYPE As String = ""
            Dim DSSUBCLASS As New DataSet
            DSSUBCLASS = cls00Connection.getDataSetZW88("SELECT * FROM HPSBCL88 WHERE SUBCLASS='TRADEINPUR' ")
            If RowCount(DSSUBCLASS) > 0 Then
                DESC = GetDsValue(DSSUBCLASS, "DESCRIPTION")
                GSTTYPE = GetDsValue(DSSUBCLASS, "GSTTYPE")
                TOTAL = Val(GetDsValue(DSQUOTE, "TradeInValue"))
                If UCase(GetDsValue(DSSUBCLASS, "ACTION")) = "ADD" Then
                    TOTAL = TOTAL
                ElseIf UCase(GetDsValue(DSSUBCLASS, "ACTION")) = "SUBTRACT" Then
                    TOTAL = -TOTAL
                End If

                getTaxBaseFactor(Val(GetDsValue(DSSUBCLASS, "GstType")))
                vTaxRatePct = vTaxRatePct * vTaxBaseFactor
                GSTAMT = Math.Round(Val(TOTAL) * (vTaxRatePct / (100 + vTaxRatePct)) + 0.000001, 2)
                VALUE = TOTAL - GSTAMT
                cls00Connection.getDataSetZW("INSERT INTO HpQuoteDet01 (QuoteNo,GroupType,Seq,Description,SubClass,value,GstType,GstAmt,Total,ENTRYSTAFF,ENTRYDATE,LASTADDEDITSTAFF,LASTADDEDITDATE,ACTION,LEDGERCODE,subledgercode) VALUES('" & cls00Regional.String_Filter(QuoteNo) & "','TRADEIN','450','" & cls00Regional.String_Filter(DESC) & "','TRADEINPUR'," & VALUE & ",'" & GSTTYPE & "'," & GSTAMT & "," & TOTAL & ",'" & vpStaffId & "',CONVERT(DATETIME,'" & Now & "',103),'" & vpStaffId & "',CONVERT(DATETIME,'" & Now & "',103),'" & GetDsValue(DSSUBCLASS, "ACTION") & "','" & GetDsValue(DSSUBCLASS, "SOLedgerCode") & "','" & GetDsValue(DSSUBCLASS, "SOSubLedgerCode") & "')")
            End If

            DSSUBCLASS.Clear()
            DSSUBCLASS = cls00Connection.getDataSetZW88("SELECT * FROM HPSBCL88 WHERE SUBCLASS='TRADEINOSFIN' ")
            If RowCount(DSSUBCLASS) > 0 Then
                DESC = GetDsValue(DSSUBCLASS, "DESCRIPTION")
                GSTTYPE = GetDsValue(DSSUBCLASS, "GSTTYPE")
                TOTAL = Val(GetDsValue(DSQUOTE, "Trade_FinOs"))
                If UCase(GetDsValue(DSSUBCLASS, "ACTION")) = "ADD" Then
                    TOTAL = TOTAL
                ElseIf UCase(GetDsValue(DSSUBCLASS, "ACTION")) = "SUBTRACT" Then
                    TOTAL = -TOTAL
                End If

                getTaxBaseFactor(Val(GetDsValue(DSSUBCLASS, "GstType")))
                vTaxRatePct = vTaxRatePct * vTaxBaseFactor
                GSTAMT = Math.Round(Val(TOTAL) * (vTaxRatePct / (100 + vTaxRatePct)) + 0.000001, 2)
                VALUE = TOTAL - GSTAMT
                cls00Connection.getDataSetZW("INSERT INTO HpQuoteDet01 (QuoteNo,GroupType,Seq,Description,SubClass,value,GstType,GstAmt,Total,ENTRYSTAFF,ENTRYDATE,LASTADDEDITSTAFF,LASTADDEDITDATE,ACTION,LEDGERCODE,subledgercode) VALUES('" & cls00Regional.String_Filter(QuoteNo) & "','TRADEIN','460','" & cls00Regional.String_Filter(DESC) & "','TRADEINOSFIN'," & VALUE & ",'" & GSTTYPE & "'," & GSTAMT & "," & TOTAL & ",'" & vpStaffId & "',CONVERT(DATETIME,'" & Now & "',103),'" & vpStaffId & "',CONVERT(DATETIME,'" & Now & "',103),'" & GetDsValue(DSSUBCLASS, "ACTION") & "','" & GetDsValue(DSSUBCLASS, "SOLedgerCode") & "','" & GetDsValue(DSSUBCLASS, "SOSubLedgerCode") & "')")
            End If
            DSSUBCLASS.Clear()
            DSSUBCLASS.Dispose()

            '*** if Agreed Cost = 0, then No 450, if AmountOS with Fin = 0, then no 460
            If Val(GetDsValue(DSQUOTE, "TradeInValue")) = 0 Then
                cls00Connection.UpdateDataZW("DELETE FROM HpQuoteDet01 where quoteno='" & cls00Regional.String_Filter(QuoteNo) & "' and GroupType='TRADEIN' AND SEQ='450' ")
            End If
            If Val(GetDsValue(DSQUOTE, "Trade_FinOs")) = 0 Then
                cls00Connection.UpdateDataZW("DELETE FROM HpQuoteDet01 where quoteno='" & cls00Regional.String_Filter(QuoteNo) & "' and GroupType='TRADEIN' AND SEQ='460' ")
            End If
            DSQUOTE.Clear()
            DSQUOTE.Dispose()
        End If

        Dim Dssum As New DataSet
        Dim dbInclNonTaxValue As Decimal = 0, dbInclNonTaxGSTValue As Decimal = 0, dbInclNonTaxTotal As Decimal = 0
        Dim dbInclTaxValue As Decimal = 0, dbInclTaxGSTValue As Decimal = 0, dbInclTaxTotal As Decimal = 0
        Dim dbInclTotalValue As Decimal = 0, dbInclTotalGSTValue As Decimal = 0, dbInclTotal As Decimal = 0
        Dssum = cls00Connection.getDataSetZW("SELECT sum(isnull(value,0)) as sumValue,sum(isnull(gstamt,0)) as sumGstAmt,sum(isnull(total,0)) as sumtotal FROM HpQuoteDet01 where quoteno='" & cls00Regional.String_Filter(QuoteNo) & "' and GroupType='INCLUDE' and (gstamt=0 OR gstamt IS NULL ) ")
        dbInclNonTaxValue = Val(GetDsValue(Dssum, "sumValue"))
        dbInclNonTaxGSTValue = Val(GetDsValue(Dssum, "sumGstAmt"))
        dbInclNonTaxTotal = Val(GetDsValue(Dssum, "sumtotal"))
        Dssum.Clear()
        Dssum = cls00Connection.getDataSetZW("SELECT sum(isnull(value,0)) as sumValue,sum(isnull(gstamt,0)) as sumGstAmt,sum(isnull(total,0)) as sumtotal FROM HpQuoteDet01 where quoteno='" & cls00Regional.String_Filter(QuoteNo) & "' and GroupType='INCLUDE' and ISNULL(gstamt,0)<>0  ")
        dbInclTaxValue = Val(GetDsValue(Dssum, "sumValue"))
        dbInclTaxGSTValue = Val(GetDsValue(Dssum, "sumGstAmt"))
        dbInclTaxTotal = Val(GetDsValue(Dssum, "sumtotal"))
        Dssum.Clear()
        dbInclTotalValue = dbInclNonTaxValue + dbInclTaxValue
        dbInclTotalGSTValue = dbInclNonTaxGSTValue + dbInclTaxGSTValue
        dbInclTotal = dbInclNonTaxTotal + dbInclTaxTotal

        cls00Connection.UpdateDataZW("update HpQuote01 set InclNonTaxValue=" & dbInclNonTaxValue & ",InclNonTaxGSTValue=" & dbInclNonTaxGSTValue & ", InclNonTaxTotal=" & dbInclNonTaxTotal &
                                                                                                 ",InclTaxValue=" & dbInclTaxValue & ",InclTaxGSTValue=" & dbInclTaxGSTValue & ",InclTaxTotal=" & dbInclTaxTotal &
                                                                                                 ",InclTotalValue=" & dbInclTotalValue & ",InclTotalGSTValue=" & dbInclTotalGSTValue & ",InclTotal=" & dbInclTotal & " where quoteno='" & cls00Regional.String_Filter(QuoteNo) & "'")
        Dssum.Clear()
        Dim dbAddnNonTaxValue As Decimal = 0, dbAddnNonTaxGSTValue As Decimal = 0, dbAddnNonTaxTotal As Decimal = 0
        Dim dbAddnTaxValue As Decimal = 0, dbAddnTaxGSTValue As Decimal = 0, dbAddnTaxTotal As Decimal = 0
        Dim dbAddnTotalValue As Decimal = 0, dbAddnTotalGSTValue As Decimal = 0, dbAddnTotal As Decimal = 0
        Dssum = cls00Connection.getDataSetZW("SELECT sum(isnull(value,0)) as sumValue,sum(isnull(gstamt,0)) as sumGstAmt,sum(isnull(total,0)) as sumtotal FROM HpQuoteDet01 where quoteno='" & cls00Regional.String_Filter(QuoteNo) & "' and GroupType='ADDITION' and (gstamt=0 OR gstamt IS NULL)  ")
        dbAddnNonTaxValue = Val(GetDsValue(Dssum, "sumValue"))
        dbAddnNonTaxGSTValue = Val(GetDsValue(Dssum, "sumGstAmt"))
        dbAddnNonTaxTotal = Val(GetDsValue(Dssum, "sumtotal"))
        Dssum.Clear()
        Dssum = cls00Connection.getDataSetZW("SELECT sum(isnull(value,0)) as sumValue,sum(isnull(gstamt,0)) as sumGstAmt,sum(isnull(total,0)) as sumtotal FROM HpQuoteDet01 where quoteno='" & cls00Regional.String_Filter(QuoteNo) & "' and GroupType='ADDITION' and ISNULL(gstamt,0)<>0 ")
        dbAddnTaxValue = Val(GetDsValue(Dssum, "sumValue"))
        dbAddnTaxGSTValue = Val(GetDsValue(Dssum, "sumGstAmt"))
        dbAddnTaxTotal = Val(GetDsValue(Dssum, "sumtotal"))
        Dssum.Clear()
        dbAddnTotalValue = dbAddnNonTaxValue + dbAddnTaxValue
        dbAddnTotalGSTValue = dbAddnNonTaxGSTValue + dbAddnTaxGSTValue
        dbAddnTotal = dbAddnNonTaxTotal + dbAddnTaxTotal

        cls00Connection.UpdateDataZW("update HpQuote01 set AddnNonTaxValue=" & dbAddnNonTaxValue & ",AddnNonTaxGSTValue=" & dbAddnNonTaxGSTValue & ", AddnNonTaxTotal=" & dbAddnNonTaxTotal &
                                                                                               ",AddnTaxValue=" & dbAddnTaxValue & ",AddnTaxGSTValue=" & dbAddnTaxGSTValue & ",AddnTaxTotal=" & dbAddnTaxTotal &
                                                                                               ",AddnTotalValue=" & dbAddnTotalValue & ",AddnTotalGSTValue=" & dbAddnTotalGSTValue & ",AddnTotal=" & dbAddnTotal & " where quoteno='" & cls00Regional.String_Filter(QuoteNo) & "'")

        Dim dbTotalPayable As Decimal = 0, dbbalance As Decimal = 0
        Dim DsFinal As New DataSet, SalesStructure As String
        DsFinal = cls00Connection.getDataSetZW("SELECT * FROM HpQuote01 where quoteno='" & cls00Regional.String_Filter(QuoteNo) & "'")
        SalesStructure = GetDsValue(DsFinal, "SalesStructure")

        Dim DSS As New DataSet
        DSS = cls00Connection.getDataSetZW("SELECT sum(isnull(value,0)) as sumValue,sum(isnull(gstamt,0)) as sumGstAmt,sum(isnull(total,0)) as sumtotal FROM HpQuoteDet01 where quoteno='" & cls00Regional.String_Filter(QuoteNo) & "' and GroupType='FINLOAN'  ")
        Dim DBSUMTOTALFINLOAN As Decimal = Val(GetDsValue(DSS, "sumtotal"))
        DSS.Clear()
        DSS = cls00Connection.getDataSetZW("SELECT sum(isnull(value,0)) as sumValue,sum(isnull(gstamt,0)) as sumGstAmt,sum(isnull(total,0)) as sumtotal FROM HpQuoteDet01 where quoteno='" & cls00Regional.String_Filter(QuoteNo) & "' and GroupType='TRADEIN'  ")
        Dim DBSUMTOTALTRADEIN As Decimal = Val(GetDsValue(DSS, "sumtotal"))
        DSS.Clear() : DSS.Dispose()

        Select Case UCase(SalesStructure)
            Case "BV"
                dbTotalPayable = (Val(GetDsValue(DsFinal, "Sell_Price")) - Val(GetDsValue(DsFinal, "InclTotal"))) + Val(GetDsValue(DsFinal, "AddnTotal")) + DBSUMTOTALFINLOAN + DBSUMTOTALTRADEIN
            Case Else
                dbTotalPayable = Val(GetDsValue(DsFinal, "Sell_Price")) + Val(GetDsValue(DsFinal, "AddnTotal")) + DBSUMTOTALFINLOAN + DBSUMTOTALTRADEIN
        End Select
        dbbalance = dbTotalPayable - Val(GetDsValue(DsFinal, "Sell_DepPaid"))

        Dim DSGST As New DataSet
        DSGST = cls00Connection.getDataSetZW("SELECT SubClass,GSTTYPE FROM HpQuoteDet01 where quoteno='" & cls00Regional.String_Filter(QuoteNo) & "' and seq='333' and GroupType='VEHVALUE' ")
        Dim Gst As String = GetDsValue(DSGST, "GSTTYPE")
        Dim vVehValueSubClass As String = GetDsValue(DSGST, "SubClass")
        DSGST.Clear() : DSGST.Dispose()

        Dim DSIncGST As New DataSet
        DSIncGST = cls00Connection.getDataSetZW88("SELECT InclusiveGST_YN FROM HPSBCL88 where SubClass='" & cls00Regional.String_Filter(vVehValueSubClass) & "' ")
        Dim vIncGST As Boolean = False
        If RowCount(DSIncGST) > 0 Then vIncGST = GetDsValue(DSIncGST, "InclusiveGST_YN")
        DSIncGST.Clear() : DSIncGST.Dispose()

        Dim DbVehValueTotal As Decimal = 0, DbVehValueValue As Decimal = 0, DbVehValueGstAmt As Decimal = 0
        DbVehValueTotal = Val(GetDsValue(DsFinal, "Sell_Price")) - Val(GetDsValue(DsFinal, "InclTotal"))

        getTaxBaseFactor(Gst)
        vTaxRatePct = vTaxRatePct * vTaxBaseFactor

        If Gst <> "GM" Then
            If vIncGST = True Then
                DbVehValueGstAmt = cls00Regional.Number_Round(Val(DbVehValueTotal) * vTaxRatePct / (100 + vTaxRatePct), 2)
            Else
                DbVehValueGstAmt = cls00Regional.Number_Round(Val(DbVehValueTotal) * vTaxRatePct / 100, 2)
            End If
        Else
            DbVehValueGstAmt = 0
        End If

        If vIncGST = False Then
            DbVehValueValue = cls00Regional.Number_Round(Val(DbVehValueTotal), 2)
            DbVehValueTotal = cls00Regional.Number_Round(Val(DbVehValueTotal) + Val(DbVehValueGstAmt), 2)

        Else
            DbVehValueValue = cls00Regional.Number_Round(Val(DbVehValueTotal) - Val(DbVehValueGstAmt), 2)
            DbVehValueTotal = cls00Regional.Number_Round(Val(DbVehValueTotal), 2)
        End If

        cls00Connection.UpdateDataZW("update HpQuoteDet01 set total=" & DbVehValueTotal & ",gstamt=" & DbVehValueGstAmt & ",value=" & DbVehValueValue & " where quoteno='" & cls00Regional.String_Filter(QuoteNo) & "' and seq='333' and GroupType='VEHVALUE' ")

        'To Add DbVehValueGstAmt to TotalPayable,balance
        If vIncGST = False Then
            dbTotalPayable = cls00Regional.Number_Round(Val(dbTotalPayable) + Val(DbVehValueGstAmt), 2)
            dbbalance = cls00Regional.Number_Round(Val(dbbalance) + Val(DbVehValueGstAmt), 2)
        End If
        cls00Connection.UpdateDataZW("update HpQuote01 set TotalPayable=" & dbTotalPayable & ",balance=" & dbbalance & " where quoteno='" & cls00Regional.String_Filter(QuoteNo) & "'")

        DsFinal.Clear()
        DsFinal.Dispose()

        pVehiQuoteCompute = True
    End Function
    Public Function pVT_Update_GenerateSales4SalesAgreetment(ByVal pCode As String, Optional pPeriod As String = "") As Boolean
        Return pVT_Update_GenerateSales4SalesAgreetment(pCode, pPeriod, False)
    End Function
    Public Function pVT_Update_GenerateSales4SalesAgreetment(ByVal pCode As String, Optional pPeriod As String = "", Optional ByVal OffsetVESL As Boolean = False) As Boolean
        pVT_Update_GenerateSales4SalesAgreetment = False
        Dim DsTemp As New DataSet
        DsTemp = cls00Connection.getDataSetZW("SELECT  distinct a.code,C.NAME,B.MODEL,B.MAKE,B.year,B.Engine_No,B.Chasis_No,b.new_used, A.* FROM HPINVT01 A LEFT OUTER JOIN " & vpSqlDatabaseZW88 & ".dbo.HPVEHI88 B ON A.Reg_no = B.Reg_no AND A.Rev = B.Rev LEFT OUTER JOIN " & vpSqlDatabaseZW88 & ".dbo.hphire88 c ON (A.Buyer_IC = C.ic_no  ) LEFT OUTER JOIN " & vpSqlDatabaseZW88 & ".dbo.hphire88 D ON (A.Seller_IC = D.IC_NO) where A.code=" & pCode)
        Dim ds As New DataSet
        Dim ContactType As String = "", CustCode As String = "", CustName As String = "", VOUCHERNUMBER As String
        Dim DueDate As Date, intSqlCode As Integer, intSqlCodeDetail As Integer, VenderInVoice As String
        Dim RefType As String, CostCode As String, ItemCode As String, ItemSubCode As String, UnitPrice As Decimal, UnitBase As Decimal, Description As String
        Dim DsCheckTemp As New DataSet, InvoiceDate As String = "", exchangeRate As Decimal = 0
        'DEBETOR
        intSqlCode = cls02Sales.InitSqlCode("m02Sales", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)

        If GetDsValue(DsTemp, "Sell_Inv") <> "" Then
            VOUCHERNUMBER = GetDsValue(DsTemp, "Sell_Inv")
        Else
            If GSSell_DefaultToSalesInv = "Y" Then
                VOUCHERNUMBER = GetDsValue(DsTemp, "Sell_Agmt")
            Else
                VOUCHERNUMBER = pGen_Inv_No(pPeriod, "S", IIf(GetDsValue(DsTemp, "new_used") = "U", False, True))
            End If
        End If
        DsCheckTemp = cls00Connection.getDataSet("SELECT * From m02Sales WHERE VoucherNumber = '" & VOUCHERNUMBER & "'")

        If RowCount(DsCheckTemp) >= 1 Then
            pVT_Update_GenerateSales4SalesAgreetment = False
            Exit Function
        End If

        If GetDsValue(DsTemp, "Sell_invdt") <> "" Then
            InvoiceDate = GetDsValue(DsTemp, "Sell_invdt")
        ElseIf GetDsValue(DsTemp, "Sell_invdt") = "" Then
            If GSSalesInvDtDefaultAsSellDate = "Y" Then
                InvoiceDate = GetDsValue(DsTemp, "SELL_DT")
            End If
        End If

        If InvoiceDate = "" Then
            If GetDsValue(DsTemp, "SELL_DELDT") <> "" Then
                InvoiceDate = GetDsValue(DsTemp, "SELL_DELDT")
            End If
        End If

        If intSqlCode <> 0 Then
            If DBSetNull2Zero("m02Sales", "code", intSqlCode) = False Then MsgBox("SET DB NULL TO 0 ERROR!")

            CustCode = GetDsValue(DsTemp, "Buyer_ic")
            ds = cls00Connection.getDataSetZW88("select SQLCODE,name,LOCAL from hphire88 where ic_no='" & cls00Regional.String_Filter(CustCode) & "'")
            ContactType = IIf(UCase(GetDsValue(ds, "LOCAL")) = "C", "COMPANY", "PERSON")
            CustName = GetDsValue(ds, "NAME")
            If RowCount(ds) > 0 Then Call cls05GD.PostZA_NameComp(GetDsValue(ds, "SQLCODE"))

            VenderInVoice = GetDsValue(DsTemp, "SELL_Inv")
            Description = "VEHICLE TRADE: SALES DEBTOR CONTRA DOCUMENT"

            DueDate = DateSerial(DateAndTime.Year(CDate(InvoiceDate)), DateAndTime.Month(CDate(InvoiceDate)), DateAndTime.Day(CDate(InvoiceDate)) + 0)

            'HEADER
            Dim AR_header_ledgerCode = vppZVTSaLedgerContra 'vppZVTSaLedgerAP
            If vppStatementFromAccount = True Then
                AR_header_ledgerCode = vppZVTSaLedgerAR
                Description = "VEHICLE TRADE: SALES DEBTOR DOCUMENT " & GetDsValue(DsTemp, "Reg_No") & "-" & GetDsValue(DsTemp, "Rev")
            End If

            If vppIsSAIncludeSARefInComments Then
                Description = "SA Ref: " & GetDsValue(DsTemp, "SARef") & " " & Description
            End If

            Dim currency As String = GetDsValue(DsTemp, "SAOrigCurrency")
            If currency.Equals(String.Empty) Then currency = vppCurrAr
            exchangeRate = Val(GetDsValue(DsTemp, "SAExchangeRate"))
            If exchangeRate = 0 Then exchangeRate = 1

            If cls02Sales.pSalesHeader_InsertRecords(VOUCHERNUMBER, (Mid(InvoiceDate, 7, 4) & Mid(InvoiceDate, 4, 2)), "", "", CDate(InvoiceDate), DueDate, ContactType, CustCode, CustName,
                                                     "", 0, "", "", GetDsValue(DsTemp, "Reg_no") & " - " & GetDsValue(DsTemp, "Rev"), GetDsValue(DsTemp, "STOCK_ID"), "", currency, exchangeRate, "",
                                                     Description, vpStaffId, vpStaffId, "", "", AR_header_ledgerCode, "", "", 0, "10", 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "",
                                                     vpStaffId, Now, GetDsValue(DsTemp, "SELLCal_Period"), "O", "", "", "", 0, 1, "", "", 0, 0, 0, 0, "", "", "", "Y", "", "",
                                                     "", "", "", "", "", "", "", "", "", "", "", "", "", 0, intSqlCode) = False Then
                MsgBox("Generate SALES Header Error!")
            End If

            cls00Connection.UpdateData("update m02Sales set source='ZWSA' , SOURCEREF='" & GetDsValue(DsTemp, "STOCK_ID") & "' ,SOURCESQLID='" & GetDsValue(DsTemp, "CODE") & "',ConsoldtNo='" & cls00Regional.String_Filter(GetDsValue(DsTemp, "ConsolidatePrintNo")) & "'  WHERE CODE=" & intSqlCode)

            Dim dshpvidt01 As New DataSet
            dshpvidt01 = cls00Connection.getDataSetZW("SELECT * FROM hpvidt01 WHERE  TYPEPS='S' AND stockid='" & cls00Regional.String_Filter(GetDsValue(DsTemp, "STOCK_ID")) & "' AND (SOURCE IS NULL OR SOURCE='')  AND SOURCEREF='ZWSA:' + LTRIM(RTRIM(STOCKID))  ORDER BY entry_no")
            If RowCount(dshpvidt01) > 0 Then
                intSqlCodeDetail = 0
                If Not vppStatementFromAccount Then ' statementFromAccount is true, did not generate DIST Details record
                    '   AR Veh Creditor  NETT DUE IN DETAIL
                    intSqlCodeDetail = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
                End If


                If intSqlCodeDetail <> 0 Then
                    If DBSetNull2Zero("m02SalesDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
                    RefType = "ZWSA:" & GetDsValue(DsTemp, "STOCK_ID")
                    ItemCode = ""
                    CostCode = GetDsValue(DsTemp, "Reg_no") & " - " & GetDsValue(DsTemp, "Rev")
                    ItemSubCode = ""
                    UnitPrice = -1 * (Val(GetDsValue(DsTemp, "SaSALESVALUE")) + Val(GetDsValue(DsTemp, "SaGST")))
                    Description = "VEHICLE TRADE: SALES DEBTOR CONTRA"

                    Dim tLedgerCode As String
                    If GetDsValue(DsTemp, "LedgerCode") <> "" Then
                        tLedgerCode = GetDsValue(DsTemp, "LedgerCode")
                    Else
                        tLedgerCode = vppZVTSaLedgerAR
                    End If

                    If cls02Sales.pSalesDetails_InsertRecords(0, VOUCHERNUMBER, "", "DIST", tLedgerCode, "", "", RefType, "NA", 0, exchangeRate, currency, 1, "", UnitPrice, UnitPrice * exchangeRate, 0, UnitPrice * exchangeRate, 0, 0, UnitPrice, UnitPrice * exchangeRate, 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", CostCode, ItemCode, "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now.Date, Now.Date, vpStaffId, 0, intSqlCodeDetail) = False Then
                        MsgBox("Generate SALES Detail Error!")
                    Else
                        cls00Connection.UpdateData("UPDATE M02SALESDET SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(Windows.Forms.SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(Windows.Forms.SystemInformation.ComputerName, 25)) & "', ItemSubCode='" & cls00Regional.String_Filter(ItemSubCode) & "' WHERE CODE=" & intSqlCodeDetail)
                    End If
                End If

                For i = 0 To RowCount(dshpvidt01) - 1
                    UnitPrice = Val(GetDsValue(dshpvidt01, "OAmount", i))
                    UnitBase = Val(GetDsValue(dshpvidt01, "Amount", i))
                    If UnitPrice = 0 Then Continue For
                    '   AR Veh SA  DETAIL
                    intSqlCodeDetail = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
                    If intSqlCodeDetail <> 0 Then
                        If DBSetNull2Zero("m02SalesDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
                        RefType = "ZWSA:" & GetDsValue(DsTemp, "STOCK_ID")
                        ItemCode = GetDsValue(dshpvidt01, "COSTTYPE", i)
                        CostCode = GetDsValue(DsTemp, "Reg_no") & " - " & GetDsValue(DsTemp, "Rev")
                        ItemSubCode = GetDsValue(dshpvidt01, "SubClass", i) 'Don't have this fi

                        Description = GetDsValue(dshpvidt01, "REMARK", i)

                        If cls02Sales.pSalesDetails_InsertRecords(0, VOUCHERNUMBER, "", "VEIS", GetDsValue(dshpvidt01, "LEDGERCODE", i), GetDsValue(dshpvidt01, "SubLedgerCode", i), "", RefType, GetDsValue(dshpvidt01, "gst_type", i), 0, exchangeRate, currency, 1, "", UnitPrice, UnitBase, 0, UnitBase, Val(GetDsValue(dshpvidt01, "OGST_AMT", i)), Val(GetDsValue(dshpvidt01, "GST_AMT", i)), UnitPrice, UnitBase, 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", CostCode, ItemCode, "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now.Date, Now.Date, vpStaffId, 0, intSqlCodeDetail) = False Then
                            MsgBox("Generate SALES Detail Error!")
                        Else
                            cls00Connection.UpdateData("UPDATE M02SALESDET SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(Windows.Forms.SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(Windows.Forms.SystemInformation.ComputerName, 25)) & "', ItemSubCode='" & cls00Regional.String_Filter(ItemSubCode) & "' WHERE CODE=" & intSqlCodeDetail)
                        End If
                    End If
                Next i

                If GSPostAccountDoNotSplitVehicleCost = True Then
                    '   TO DISTRIBUTE THE LEDGER AGAINST STOCK ONHAND & VEHICLE COST OF GOOD SOLD
                    If vppZVTSALedgerVEHCOGSGM <> "" And vppZVTSALedgerStockOnHandGM <> "" Then
                        Call pGenerateZVTSALedger(DsTemp, VOUCHERNUMBER, vppZVTSALedgerStockOnHandGM, vppZVTSALedgerVEHCOGSGM, exchangeRate)
                    End If
                Else
                    For i = 0 To RowCount(dshpvidt01) - 1
                        '   TO DISTRIBUTE THE LEDGER AGAINST STOCK ONHAND & VEHICLE COST OF GOOD SOLD
                        Select Case GetDsValue(dshpvidt01, "SubClass", i).ToUpper
                            Case "VEHVALUEDI", "VEHVALUEDM"
                                If vppZVTSALedgerStockOnHandDMDI <> "" AndAlso vppZVTSALedgerVEHCOGSDMDI <> "" Then
                                    Call pGenerateZVTSALedger(DsTemp, VOUCHERNUMBER, vppZVTSALedgerStockOnHandDMDI, vppZVTSALedgerVEHCOGSDMDI, exchangeRate)
                                End If

                            Case "VEHVALUEGM"
                                If GetDsValue(DsTemp, "new_used") = "U" AndAlso vppZVTSALedgerStockOnHandGM <> "" AndAlso vppZVTSALedgerVEHCOGSGM <> "" Then
                                    Call pGenerateZVTSALedger(DsTemp, VOUCHERNUMBER, vppZVTSALedgerStockOnHandGM, vppZVTSALedgerVEHCOGSGM, exchangeRate)
                                End If

                            Case "VEHVALUESR"
                                Using ds1 = cls00Connection.getDataSetZW("
                                        Select * From hpvidt01 WHERE  (TYPEPS='P' or SubCode ='VEIP' ) AND (SOURCE IS NULL OR SOURCE='')  AND
                                        (SOURCEREF='ZWPA:' + LTRIM(RTRIM(STOCKID)) or SOURCEREF='ZWPO:' + LTRIM(RTRIM(STOCKID))) AND
                                        stockid='" & cls00Regional.String_Filter(GetDsValue(DsTemp, "STOCK_ID")) & "' and GST_Type = 'DM' ")
                                    If RowCount(ds1) > 0 Then
                                        If vppZVTSALedgerStockOnHandDMDI <> "" AndAlso vppZVTSALedgerVEHCOGSDMDI <> "" Then
                                            Call pGenerateZVTSALedger(DsTemp, VOUCHERNUMBER, vppZVTSALedgerStockOnHandDMDI, vppZVTSALedgerVEHCOGSDMDI, exchangeRate)
                                        End If
                                    Else
                                        If (GSSAPostAccountBypassNewVehicleChecking OrElse GetDsValue(DsTemp, "new_used") = "N") AndAlso vppZVTSALedgerStockOnHandSR <> "" AndAlso vppZVTSALedgerVEHCOGSSR <> "" Then
                                            Call pGenerateZVTSALedger(DsTemp, VOUCHERNUMBER, vppZVTSALedgerStockOnHandSR, vppZVTSALedgerVEHCOGSSR, exchangeRate)
                                        End If
                                    End If
                                End Using
                            Case "VEHVALUEZR"
                                If (GSSAPostAccountBypassNewVehicleChecking OrElse GetDsValue(DsTemp, "new_used") = "N") AndAlso vppZVTSALedgerStockOnHandZR <> "" AndAlso vppZVTSALedgerVEHCOGSZR <> "" Then
                                    Call pGenerateZVTSALedger(DsTemp, VOUCHERNUMBER, vppZVTSALedgerStockOnHandZR, vppZVTSALedgerVEHCOGSZR, exchangeRate)
                                End If
                        End Select
                    Next
                End If

                If vppZVTSALEDGERCOECOGS <> "" And vppZVTSALEDGERCOEONHAND <> "" And Val(GetDsValue(DsTemp, "costTCOE")) <> 0 Then
                    '   TO DISTRIBUTE THE LEDGER AGAINST STOCK ONHAND & VEHICLE COST OF GOOD SOLD
                    intSqlCodeDetail = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
                    If intSqlCodeDetail <> 0 Then
                        If DBSetNull2Zero("m02SalesDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
                        RefType = "ZWSA: " & GetDsValue(DsTemp, "STOCK_ID")
                        ItemCode = ""
                        CostCode = GetDsValue(DsTemp, "Reg_no") & " - " & GetDsValue(DsTemp, "Rev")
                        ItemSubCode = ""
                        UnitPrice = -1 * Val(GetDsValue(DsTemp, "costTCOE"))
                        Description = "VEHICLE TRADE: VEHICLE COST OF GOOD SOLD"

                        If cls02Sales.pSalesDetails_InsertRecords(0, VOUCHERNUMBER, "", "DIST", vppZVTSALEDGERCOECOGS, "", "", RefType, "NA", 0, exchangeRate, currency, 1, "", UnitPrice, UnitPrice * exchangeRate, 0, UnitPrice * exchangeRate, 0, 0, UnitPrice, UnitPrice * exchangeRate, 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", CostCode, ItemCode, "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now.Date, Now.Date, vpStaffId, 0, intSqlCodeDetail) = False Then
                            MsgBox("Generate SALES Detail Error!")
                        Else
                            cls00Connection.UpdateData("UPDATE M02SALESDET SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(Windows.Forms.SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(Windows.Forms.SystemInformation.ComputerName, 25)) & "', ItemSubCode='" & cls00Regional.String_Filter(ItemSubCode) & "' WHERE CODE=" & intSqlCodeDetail)
                        End If
                    End If

                    intSqlCodeDetail = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
                    If intSqlCodeDetail <> 0 Then
                        If DBSetNull2Zero("m02SalesDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
                        RefType = "ZWSA:" & GetDsValue(DsTemp, "STOCK_ID")
                        ItemCode = ""
                        CostCode = GetDsValue(DsTemp, "Reg_no") & " - " & GetDsValue(DsTemp, "Rev")
                        ItemSubCode = ""
                        UnitPrice = Val(GetDsValue(DsTemp, "costTCOE"))
                        Description = "VEHICLE TRADE: STOCK ONHAND"

                        If cls02Sales.pSalesDetails_InsertRecords(0, VOUCHERNUMBER, "", "DIST", vppZVTSALEDGERCOEONHAND, "", "", RefType, "NA", 0, exchangeRate, currency, 1, "", UnitPrice, UnitPrice * exchangeRate, 0, UnitPrice * exchangeRate, 0, 0, UnitPrice, UnitPrice * exchangeRate, 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", CostCode, ItemCode, "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now.Date, Now.Date, vpStaffId, 0, intSqlCodeDetail) = False Then
                            MsgBox("Generate SALES Detail Error!")
                        Else
                            cls00Connection.UpdateData("UPDATE M02SALESDET SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(Windows.Forms.SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(Windows.Forms.SystemInformation.ComputerName, 25)) & "', ItemSubCode='" & cls00Regional.String_Filter(ItemSubCode) & "' WHERE CODE=" & intSqlCodeDetail)
                        End If
                    End If
                End If

                If vppZVTSALEDGERPARFCOGS <> "" And vppZVTSALEDGERPARFONHAND <> "" And Val(GetDsValue(DsTemp, "costTPARF")) <> 0 Then
                    '   TO DISTRIBUTE THE LEDGER AGAINST STOCK ONHAND & VEHICLE COST OF GOOD SOLD
                    intSqlCodeDetail = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
                    If intSqlCodeDetail <> 0 Then
                        If DBSetNull2Zero("m02SalesDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
                        RefType = "ZWSA:" & GetDsValue(DsTemp, "STOCK_ID")
                        ItemCode = ""
                        CostCode = GetDsValue(DsTemp, "Reg_no") & " - " & GetDsValue(DsTemp, "Rev")
                        ItemSubCode = ""
                        UnitPrice = -1 * Val(GetDsValue(DsTemp, "costTPARF"))
                        Description = "VEHICLE TRADE: VEHICLE COST OF GOOD SOLD"

                        If cls02Sales.pSalesDetails_InsertRecords(0, VOUCHERNUMBER, "", "DIST", vppZVTSALEDGERPARFCOGS, "", "", RefType, "NA", 0, exchangeRate, currency, 1, "", UnitPrice, UnitPrice * exchangeRate, 0, UnitPrice * exchangeRate, 0, 0, UnitPrice, UnitPrice * exchangeRate, 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", CostCode, ItemCode, "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now.Date, Now.Date, vpStaffId, 0, intSqlCodeDetail) = False Then
                            MsgBox("Generate SALES Detail Error!")
                        Else
                            cls00Connection.UpdateData("UPDATE M02SALESDET SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(Windows.Forms.SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(Windows.Forms.SystemInformation.ComputerName, 25)) & "', ItemSubCode='" & cls00Regional.String_Filter(ItemSubCode) & "' WHERE CODE=" & intSqlCodeDetail)
                        End If
                    End If

                    intSqlCodeDetail = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
                    If intSqlCodeDetail <> 0 Then
                        If DBSetNull2Zero("m02SalesDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
                        RefType = "ZWSA:" & GetDsValue(DsTemp, "STOCK_ID")
                        ItemCode = ""
                        CostCode = GetDsValue(DsTemp, "Reg_no") & " - " & GetDsValue(DsTemp, "Rev")
                        ItemSubCode = ""
                        UnitPrice = Val(GetDsValue(DsTemp, "costTPARF"))
                        Description = "VEHICLE TRADE: STOCK ONHAND"

                        If cls02Sales.pSalesDetails_InsertRecords(0, VOUCHERNUMBER, "", "DIST", vppZVTSALEDGERPARFONHAND, "", "", RefType, "NA", 0, exchangeRate, currency, 1, "", UnitPrice, UnitPrice * exchangeRate, 0, UnitPrice * exchangeRate, 0, 0, UnitPrice, UnitPrice * exchangeRate, 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", CostCode, ItemCode, "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now.Date, Now.Date, vpStaffId, 0, intSqlCodeDetail) = False Then
                            MsgBox("Generate SALES Detail Error!")
                        Else
                            cls00Connection.UpdateData("UPDATE M02SALESDET SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(Windows.Forms.SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(Windows.Forms.SystemInformation.ComputerName, 25)) & "', ItemSubCode='" & cls00Regional.String_Filter(ItemSubCode) & "' WHERE CODE=" & intSqlCodeDetail)
                        End If
                    End If
                End If
            End If
            If OffsetVESL = True Then
                pGenerateOffsetVESLOnSales(DsTemp, VOUCHERNUMBER)
            End If
            'Call cls02Sales.UpdateHeaderBASE_GST(VOUCHERNUMBER)
            Call cls02GL.UpdateHeader(VOUCHERNUMBER, "ARIN")

            Call cls05MI.pUpdateARIN(VOUCHERNUMBER, "U")
            cls00Connection.UpdateDataZW("UPDATE HPINVT01 SET Sell_Inv='" & VOUCHERNUMBER & "',SELL_INVDT = Convert(Datetime,'" & InvoiceDate & "',103)  WHERE CODE=" & pCode)
        End If

        ds.Clear() : ds.Dispose()
        DsTemp.Clear() : DsTemp.Dispose()
        pVT_Update_GenerateSales4SalesAgreetment = True
    End Function

    Private Sub pGenerateZVTSALedger(ByVal dsTemp As DataSet, ByVal pVoucherNumber As String, ByVal pLedgerStockOnHand As String, ByVal pLedgerVEHCOGS As String, ByVal exRate As Decimal)
        Dim intSqlCodeDetail As Integer
        Dim RefType As String, CostCode As String, ItemCode As String, ItemSubCode As String, UnitPrice As Decimal, Description As String
        intSqlCodeDetail = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
        If intSqlCodeDetail <> 0 Then
            If DBSetNull2Zero("m02SalesDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
            RefType = "ZWSA:" & GetDsValue(dsTemp, "STOCK_ID")
            ItemCode = ""
            CostCode = GetDsValue(dsTemp, "Reg_no") & " - " & GetDsValue(dsTemp, "Rev")
            ItemSubCode = ""
            UnitPrice = -1 * Val(GetDsValue(dsTemp, "costTVEHCOST"))
            Description = "VEHICLE TRADE: VEHICLE COST OF GOOD SOLD"

            If cls02Sales.pSalesDetails_InsertRecords(0, pVoucherNumber, "", "DIST", pLedgerVEHCOGS, "", "", RefType, "NA", 0, 1, vppCurrAr, 1, "", UnitPrice, UnitPrice * exRate, 0, UnitPrice * exRate, 0, 0, UnitPrice, UnitPrice * exRate, 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", CostCode, ItemCode, "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now.Date, Now.Date, vpStaffId, 0, intSqlCodeDetail) = False Then
                MsgBox("Generate SALES Detail Error!")
            Else
                cls00Connection.UpdateData("UPDATE M02SALESDET SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(Windows.Forms.SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(Windows.Forms.SystemInformation.ComputerName, 25)) & "', ItemSubCode='" & cls00Regional.String_Filter(ItemSubCode) & "' WHERE CODE=" & intSqlCodeDetail)
            End If
        End If

        intSqlCodeDetail = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
        If intSqlCodeDetail <> 0 Then
            If DBSetNull2Zero("m02SalesDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
            RefType = "ZWSA:" & GetDsValue(dsTemp, "STOCK_ID")
            ItemCode = ""
            CostCode = GetDsValue(dsTemp, "Reg_no") & " - " & GetDsValue(dsTemp, "Rev")
            ItemSubCode = ""
            UnitPrice = Val(GetDsValue(dsTemp, "costTVEHCOST"))
            Description = "VEHICLE TRADE: STOCK ONHAND"

            If cls02Sales.pSalesDetails_InsertRecords(0, pVoucherNumber, "", "DIST", pLedgerStockOnHand, "", "", RefType, "NA", 0, 1, vppCurrAr, 1, "", UnitPrice, UnitPrice * exRate, 0, UnitPrice * exRate, 0, 0, UnitPrice, UnitPrice * exRate, 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", CostCode, ItemCode, "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now.Date, Now.Date, vpStaffId, 0, intSqlCodeDetail) = False Then
                MsgBox("Generate SALES Detail Error!")
            Else
                cls00Connection.UpdateData("UPDATE M02SALESDET SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(Windows.Forms.SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(Windows.Forms.SystemInformation.ComputerName, 25)) & "', ItemSubCode='" & cls00Regional.String_Filter(ItemSubCode) & "' WHERE CODE=" & intSqlCodeDetail)
            End If
        End If
    End Sub

    Public Function pVT_Reverse_DeleteSales4SalesAgreetment(ByVal pCode As String) As Boolean
        pVT_Reverse_DeleteSales4SalesAgreetment = False
        Dim DsTemp As New DataSet
        DsTemp = cls00Connection.getDataSetZW("SELECT  distinct a.code,C.NAME,B.MODEL,B.MAKE,B.year,B.Engine_No,B.Chasis_No,b.new_used, A.* FROM HPINVT01 A LEFT OUTER JOIN " & vpSqlDatabaseZW88 & ".dbo.HPVEHI88 B ON A.Reg_no = B.Reg_no AND A.Rev = B.Rev LEFT OUTER JOIN " & vpSqlDatabaseZW88 & ".dbo.hphire88 c ON (A.Buyer_IC = C.ic_no  ) LEFT OUTER JOIN " & vpSqlDatabaseZW88 & ".dbo.hphire88 D ON (A.Seller_IC = D.IC_NO) where A.code=" & pCode)
        If RowCount(DsTemp) <= 0 Then Exit Function
        Dim ds As New DataSet
        'check
        ds = cls00Connection.getDataSet("select * from m02sales where source='ZWSA' and SOURCESQLID='" & GetDsValue(DsTemp, "CODE") & "' and  GLSTATUS<>'O'  ")
        If RowCount(ds) > 0 Then
            MsgBox("Reverse Not Allowed ! Document : " & GetDsValue(ds, "vouchernumber") & " is already GOGL !", vbCritical)
            Exit Function
        End If
        ds.Clear()
        'delete
        ds = cls00Connection.getDataSet("select * from m02sales where source='ZWSA' and SOURCESQLID='" & GetDsValue(DsTemp, "CODE") & "'   ")
        For i = 0 To RowCount(ds) - 1
            cls00Connection.UpdateData("delete from m02salesdet where vouchernumber='" & cls00Regional.String_Filter(GetDsValue(ds, "vouchernumber", i)) & "'", vpRecordsAffected, vpConnStr)
            cls00Connection.UpdateData("delete from m02sales where vouchernumber='" & cls00Regional.String_Filter(GetDsValue(ds, "vouchernumber", i)) & "'", vpRecordsAffected, vpConnStr)
        Next i
        ds.Clear()

        ds.Clear() : ds.Dispose()
        DsTemp.Clear() : DsTemp.Dispose()
        pVT_Reverse_DeleteSales4SalesAgreetment = True
    End Function
    'finish
    Public Function ReposeSalesOrderDetalsIntoSalesAgmt(ByVal vQuoteno As String, ByVal vStockid As String, ByVal vISAdjust As Boolean) As Boolean
        ReposeSalesOrderDetalsIntoSalesAgmt = False
        cls00Connection.UpdateDataZW("DELETE  FROM hpvidt01 WHERE  (TYPEPS='S' or SubCode ='VEIS') AND (SOURCE IS NULL OR SOURCE='')  AND SOURCEREF='ZWSA:' + LTRIM(RTRIM(STOCKID)) AND stockid='" & cls00Regional.String_Filter(vStockid) & "' ")
        Dim dsTemp As New DataSet
        dsTemp = cls00Connection.getDataSetZW("SELECT * FROM hpquote01 WHERE QuoteNo = '" & vQuoteno & "'")

        Dim dsinvt As New DataSet
        dsinvt = cls00Connection.getDataSetZW("SELECT * FROM hpinvt01 WHERE stock_id = '" & vStockid & "'")

        Dim DsSODet As New DataSet
        DsSODet = cls00Connection.getDataSetZW("SELECT * FROM hpquotedet01 WHERE QuoteNo = '" & vQuoteno & "'")

        If RowCount(DsSODet) > 0 Then
            For x = 0 To RowCount(DsSODet) - 1
                If GetDsValue(DsSODet, "GroupType", x) = "INCLUDE" And UCase(GetDsValue(dsTemp, "SalesStructure")) = "BV" Then
                    Continue For
                End If
                If (GetDsValue(DsSODet, "subclass", x) = "FINLOAN" And GetDsValue(DsSODet, "GroupType", x) = "FINLOAN") Or
                        (GetDsValue(DsSODet, "subclass", x) = "TRADEINPUR" And GetDsValue(DsSODet, "GroupType", x) = "TRADEIN") Or
                        (GetDsValue(DsSODet, "subclass", x) = "TRADEINOSFIN" And GetDsValue(DsSODet, "GroupType", x) = "TRADEIN") Then
                    Continue For
                End If
                Dim codedet As String = ""
                If pGenerateSalesAgrmentDet(vStockid, GetDsValue(dsinvt, "sell_agmt"), GetDsValue(dsTemp, "quoteno"), GetDsValue(dsTemp, "quotedate"), GetDsValue(DsSODet, "subclass", x), GetDsValue(DsSODet, "gsttype", x), Val(GetDsValue(DsSODet, "value", x)), cls00GST.Gst_Rate(GetDsValue(DsSODet, "gsttype", x)), Val(GetDsValue(DsSODet, "gstamt", x)), GetDsValue(DsSODet, "ledgercode", x), GetDsValue(DsSODet, "subledgercode", x), GetDsValue(DsSODet, "subclass", x), GetDsValue(DsSODet, "description", x), GetDsValue(DsSODet, "CODE", x), Val(GetDsValue(dsTemp, "ExchangeRate"))) = False Then
                    MsgBox("Generate SALES AGREEMENT DETAILS error !")
                    Exit Function
                End If
            Next x
        End If
        DsSODet.Clear()
        DsSODet.Dispose()

        Call pSO_LoanInfo_PostTo_StockMaster(vStockid)
        Call cls05VT.pRecalculateStockMaster_4SalesAgreement(vStockid)

        ReposeSalesOrderDetalsIntoSalesAgmt = True
    End Function
    'finish
    Public Function pGenerateSalesAgrmentDet(ByVal Stock_ID As String, ByVal Sell_Agmt As String, ByVal Journal_No As String, ByVal Journal_Dt As String,
                                             ByVal CostType As String, ByVal GstType As String, ByVal Amount As Decimal, ByVal Gst_Rate As Decimal, ByVal Gst_Amt As Decimal,
                                             ByVal LedgerCode As String, ByVal SubLedgerCode As String, ByVal SubClass As String, ByVal Remark As String, ByVal SourcesqlID As String,
                                             ByVal exchangeRate As Decimal) As Boolean
        pGenerateSalesAgrmentDet = False

        Dim intSqlCode As Integer = cls05VT.InitSqlCode4hpvidt01("hpvidt01", "LASTADDEDITSTAFF", "ENTRYSTAFF", vpStaffId, vpConnStrZW)
        If intSqlCode = 0 Then Exit Function

        If exchangeRate = 0 Then exchangeRate = 1

        Dim OAmount As Decimal = Amount
        Amount = OAmount * exchangeRate
        Dim OGSTAmt As Decimal = Gst_Amt
        Gst_Amt = OGSTAmt * exchangeRate

        Dim conn As New SqlConnection(vpConnStrZW)
        Try
            Dim strSql As String = " UPDATE hpvidt01 SET " &
                                    " Sell_Agmt =@txtSubSell_Agmt, " &
                                    " TypePS ='S'," &
                                    " subcode ='VEIS'," &
                                    " SOURCEREF ='ZWSA:" & Stock_ID & "'," &
                                    " Sourcesqlid =@txtSourcesqlID," &
                                    " Journal_No=@txtJournal_No," &
                                    " Journal_Dt=@txtJournal_Dt , " &
                                    " CostType=@txtCostType , " &
                                    " gst_type=@txtGstType , " &
                                    " Amount=@txtAmount , " &
                                    " OAmount=@txtOAmount , " &
                                    " Gst_Rate=@txtGst_Rate , " &
                                    " Gst_Amt=@txtGst_Amt , " &
                                    " OGst_Amt=@txtOGst_Amt , " &
                                    " LedgerCode=@txtLedgerCode , " &
                                    " SubLedgerCode=@txtSubLedgerCode , " &
                                    " SubClass =@txtSubClass, " &
                                    " Remark=@txtRemark , " &
                                    " Entry_No=@txtEntry_No , " &
                                    " Entry_Dt=@txtEntry_Dt , " &
                                    " StockID =@txtStock_ID, " &
                                    " ENTRYSTAFF  =@VENTRYSTAFF   ," &
                                    " ENTRYDATE  =@vENTRYDATE   ," &
                                    " LastAddEditdATE  =@VLastAddEditdATE   ," &
                                    " LastAddEditStaff  =@vLastAddEditStaff   " &
                                    " WHERE [UNIQUE] =@Code "
            ' Establish Connection
            conn.Open()

            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            ' Add Parameters
            cmdSql.Parameters.Add(New SqlParameter("@txtSubSell_Agmt", SqlDbType.NVarChar)).Value = Sell_Agmt
            cmdSql.Parameters.Add(New SqlParameter("@txtJournal_No", SqlDbType.NVarChar)).Value = Journal_No
            cmdSql.Parameters.Add(New SqlParameter("@txtSourcesqlID", SqlDbType.NVarChar)).Value = SourcesqlID
            cmdSql.Parameters.Add(New SqlParameter("@txtJournal_Dt", SqlDbType.DateTime)).Value = IIf(IsDate(Journal_Dt), Journal_Dt, DBNull.Value)

            If CostType.Trim <> "" Then
                cmdSql.Parameters.Add(New SqlParameter("@txtCostType", SqlDbType.NVarChar)).Value = Strings.Left(CostType, 10)
            Else
                cmdSql.Parameters.Add(New SqlParameter("@txtCostType", SqlDbType.NVarChar)).Value = Strings.Left(SubClass, 10)
            End If

            cmdSql.Parameters.Add(New SqlParameter("@txtGstType", SqlDbType.NVarChar)).Value = GstType
            cmdSql.Parameters.Add(New SqlParameter("@txtAmount", SqlDbType.Decimal)).Value = Amount
            cmdSql.Parameters.Add(New SqlParameter("@txtOAmount", SqlDbType.Decimal)).Value = OAmount
            cmdSql.Parameters.Add(New SqlParameter("@txtGst_Rate", SqlDbType.Decimal)).Value = Gst_Rate
            cmdSql.Parameters.Add(New SqlParameter("@txtGst_Amt", SqlDbType.Decimal)).Value = Gst_Amt
            cmdSql.Parameters.Add(New SqlParameter("@txtOGst_Amt", SqlDbType.Decimal)).Value = OGSTAmt
            cmdSql.Parameters.Add(New SqlParameter("@txtLedgerCode", SqlDbType.NVarChar)).Value = LedgerCode
            cmdSql.Parameters.Add(New SqlParameter("@txtSubLedgerCode", SqlDbType.NVarChar)).Value = SubLedgerCode
            cmdSql.Parameters.Add(New SqlParameter("@txtSubClass", SqlDbType.NVarChar)).Value = SubClass
            cmdSql.Parameters.Add(New SqlParameter("@txtRemark", SqlDbType.NVarChar)).Value = Remark

            Dim DS As New DataSet, vEntry_No As String
            DS = cls00Connection.getDataSet("SELECT vpts_no FROM hpcompvs" & vpScreenType & "", vpConnStrZW)
            vEntry_No = Trim(Str(GetDsValue(DS, "vpts_no")))
            vEntry_No = Year(Now) & "-" & Strings.Right("00000" + vEntry_No, 5)
            DS.Clear() : DS.Dispose()

            cmdSql.Parameters.Add(New SqlParameter("@txtEntry_No", SqlDbType.NVarChar)).Value = vEntry_No  ' txtEntry_No.Text
            cmdSql.Parameters.Add(New SqlParameter("@txtEntry_Dt", SqlDbType.DateTime)).Value = Now.Date ' DBNull.Value
            cmdSql.Parameters.Add(New SqlParameter("@txtStock_ID", SqlDbType.NVarChar)).Value = Stock_ID
            cmdSql.Parameters.Add(New SqlParameter("@VENTRYSTAFF", SqlDbType.NVarChar)).Value = vpStaffId
            cmdSql.Parameters.Add(New SqlParameter("@vENTRYDATE", SqlDbType.DateTime)).Value = Now.Date
            cmdSql.Parameters.Add(New SqlParameter("@vLastAddEditStaff", SqlDbType.NVarChar)).Value = vpStaffId
            cmdSql.Parameters.Add(New SqlParameter("@VLastAddEditdATE", SqlDbType.DateTime)).Value = Now.Date
            cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal)).Value = intSqlCode


            ' Execute Query
            cmdSql.ExecuteNonQuery()
            cls00Connection.UpdateData("UPDATE hpcompvs" & vpScreenType & " SET vpts_no=isnull(vpts_no,0)+1", vpConnStrZW)
            pGenerateSalesAgrmentDet = True
        Catch ex As Exception
            MsgBox("<f05VehSubSalesAgrEditDet.pSqlAddDetRecord> " & ex.Message)
        Finally
            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        End Try
    End Function

    Public Function pGen_Inv_No(ByVal vPeriod As String, ByVal vPS As String, ByVal isNewCar As Boolean) As String
        pGen_Inv_No = ""
        If vPeriod = "" Then
            vPeriod = Format(Now.Date, "yyyyMM")
        End If

        Dim isUsedSharedFormat As Boolean = True
        Dim width As Integer = 0, invFormat As String = "", invWidth As Integer = 0, invPrefix As String = "", invNo As Integer = 0
        Dim fieldInvNo As String = ""

        Using ds As DataSet = cls00Connection.getDataSetZW("SELECT IsVTPurNUSameInv, IsVTSellNUSameInv, 
                Pur_InvNewPre, Pur_InvNew, Pur_InvOldPre, Pur_InvOld, Pur_InvPre, Pur_Inv, 
                Sell_InvNewPre, Sell_InvNew, Sell_InvOldPre, Sell_InvOld, Sell_InvPre, Sell_Inv,
                Pur_InvWidth, Sell_InvWidth FROM hpcompvs" & vpScreenType & "")

            Using dsComp01 As DataSet = cls00Connection.getDataSetZW("select Sell_InvNewWidth, Sell_InvOldWidth, Sell_InvNewFmt, Sell_InvOldFmt, Sell_InvShareFmt from hpcomp01" & vpScreenType & "")

                Select Case vPS
                    Case "S"
                        isUsedSharedFormat = GetDsValue(ds, "IsVTSellNUSameInv")
                    Case Else ' P or empty
                        isUsedSharedFormat = GetDsValue(ds, "IsVTPurNUSameInv")
                End Select

                If isUsedSharedFormat Then

                    invFormat = GetDsValue(dsComp01, "Sell_InvShareFmt")
                    Select Case vPS
                        Case "S"
                            invWidth = Val(GetDsValue(ds, "Sell_InvWidth"))
                            invPrefix = GetDsValue(ds, "Sell_InvPre")
                            invNo = Val(GetDsValue(ds, "Sell_Inv"))
                            fieldInvNo = "Sell_Inv"
                        Case Else ' P or empty
                            invWidth = Val(GetDsValue(ds, "Pur_InvWidth"))
                            invPrefix = GetDsValue(ds, "Pur_InvPre")
                            invNo = Val(GetDsValue(ds, "Pur_Inv"))
                            fieldInvNo = "Pur_Inv"
                    End Select
                Else
                    Select Case vPS
                        Case "S"
                            If isNewCar Then
                                invFormat = GetDsValue(dsComp01, "Sell_InvNewFmt")
                                invWidth = Val(GetDsValue(dsComp01, "Sell_InvNewWidth"))
                                invPrefix = GetDsValue(ds, "Sell_InvNewPre")
                                invNo = Val(GetDsValue(ds, "Sell_InvNew"))
                                fieldInvNo = "Sell_InvNew"
                            Else
                                invFormat = GetDsValue(dsComp01, "Sell_InvOldFmt")
                                invWidth = Val(GetDsValue(dsComp01, "Sell_InvOldWidth"))
                                invPrefix = GetDsValue(ds, "Sell_InvOldPre")
                                invNo = Val(GetDsValue(ds, "Sell_InvOld"))
                                fieldInvNo = "Sell_InvOld"
                            End If
                        Case Else ' P or empty
                            If isNewCar Then
                                invFormat = GetDsValue(dsComp01, "Sell_InvNewFmt")
                                invWidth = Val(GetDsValue(dsComp01, "Sell_InvNewWidth"))
                                invPrefix = GetDsValue(ds, "Pur_InvNewPre")
                                invNo = Val(GetDsValue(ds, "Pur_InvNew"))
                                fieldInvNo = "Pur_InvNew"
                            Else
                                invFormat = GetDsValue(dsComp01, "Sell_InvOldFmt")
                                invWidth = Val(GetDsValue(dsComp01, "Sell_InvOldWidth"))
                                invPrefix = GetDsValue(ds, "Pur_InvOldPre")
                                invNo = Val(GetDsValue(ds, "Pur_InvOld"))
                                fieldInvNo = "Pur_InvOld"
                            End If
                    End Select
                End If

            End Using

        End Using

        If invFormat = "YYYYMM" Then
            vPeriod = Strings.Left(vPeriod, 6)
        Else
            vPeriod = Strings.Left(vPeriod, 4)
        End If

        pGen_Inv_No = Trim(invPrefix) & vPeriod & "-" & Format(invNo, Strings.Left("00000000", invWidth))
        cls00Connection.UpdateDataZW("UPDATE hpcompvs" & vpScreenType & " SET " & fieldInvNo & "=ISNULL(" & fieldInvNo & ",0)+1")
    End Function

    Public Sub VCMM_PAYV(ByVal pDsHeader As DataSet, ByVal pDsDetail As DataSet, ByVal I As Integer, ByVal pAction As String)
        If pAction = "U" Then
            Dim dsTotalValueBase, dsIsExist As DataSet
            Dim TotalValueBase As Decimal = 0
            dsIsExist = cls00Connection.getDataSetZW("SELECT * FROM hpvcmm01 WHERE STOCK_ID='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "' and TYPE ='P' and SALESMAN ='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "SubType", I)) & "'")
            If dsIsExist.Tables(0).Rows.Count > 0 Then
                Dim remark As String = GetDsValue(dsIsExist, "Remark")
                If GetDsValue(pDsDetail, "RefSQLID", I) = "" Or Val(GetDsValue(pDsDetail, "RefSQLID", I)) = 0 Then
                    dsTotalValueBase = cls00Connection.getDataSet("select SUM(ISNULL(B.ValueBase,0)) as totalValueBase from m02Payv A,m02PayvDet B where  A.VoucherNumber=B.VoucherNumber AND A.PostStatus='P' AND B.RefType='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "' and B.ItemCode ='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "ItemCode", I)) & "' and B.SubType ='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "SubType", I)) & "' AND B.SubCode ='VECM'")
                    TotalValueBase = Val(GetDsValue(dsTotalValueBase, "totalValueBase"))
                    remark = remark & GetDsValue(pDsDetail, "Description", I)
                    If GetDsValue(pDsDetail, "ItemCode", I) = "SALESCOM" Or GetDsValue(pDsDetail, "ItemCode", I) = "PURCOM" Then
                        cls00Connection.UpdateDataZW("update hpvcmm01 set CHQ_NO='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "Cheque")) & "', Remark= '" & cls00Regional.String_Filter(Strings.Left(remark, 100)) & "' WHERE STOCK_ID='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "' and TYPE ='P' and SALESMAN ='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "SubType", I)) & "' and Journal_No='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "VoucherNumber")) & "'")
                    Else
                        cls00Connection.UpdateDataZW("update hpvcmm01 set TTL_PAID=" & TotalValueBase & ",CHQ_NO='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "Cheque")) & "', Remark= '" & cls00Regional.String_Filter(Strings.Left(remark, 100)) & "' WHERE STOCK_ID='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "' and TYPE ='P' and SALESMAN ='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "SubType", I)) & "' and Journal_No='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "VoucherNumber")) & "'")
                    End If
                Else
                    dsTotalValueBase = cls00Connection.getDataSet("select SUM(ISNULL(ValueBase,0)) as totalValueBase from m02PayvDet A left outer join m02Payv B on A.VoucherNumber=B.VoucherNumber where SubCode='VECM' and RefSQLID=" & GetDsValue(pDsDetail, "RefSQLID", I) & " AND PostStatus='P'")
                    TotalValueBase = Format2Value(GetDsValue(dsTotalValueBase, "totalValueBase"))
                    remark = remark & GetDsValue(pDsDetail, "Description", I)
                    cls00Connection.UpdateDataZW("update hpvcmm01 set TTL_PAID=" & TotalValueBase & ",CHQ_NO='" & GetDsValue(pDsHeader, "Cheque") & "', Remark= '" & cls00Regional.String_Filter(Strings.Left(remark, 100)) & "' where RowId=" & GetDsValue(pDsDetail, "RefSQLID", I))
                End If
            End If
        End If

        If GetDsValue(pDsDetail, "ITEMSUBCODE", I).StartsWith("Broker") And GetDsValue(pDsDetail, "SubCode", I) = "VECM" And GetDsValue(pDsDetail, "ItemCode", I) = "BRCOMM" Then
            If GetDsValue(pDsDetail, "ITEMSUBCODE", I) = "Broker1" Then
                cls00Connection.UpdateDataZW("update hpinvt01 set Br1_comm=(SELECT Round(SUM(A.COMMISSION),2) FROM HPVCMM01 A Inner Join " & vpSqlDatabase & ".DBO.m02PayvDet B On A.DocType='PAYV' And A.SourceSQLID=B.CODE WHERE A.Stock_ID=N'" & GetDsValue(pDsDetail, "RefType", I) & "' And ITEMSUBCODE='BROKER1'),Broker1=(SELECT TOP 1 B.SubType FROM HPVCMM01 A Inner Join " & vpSqlDatabase & ".DBO.m02PayvDet B On A.DocType='PAYV' And A.SourceSQLID=B.CODE WHERE A.Stock_ID=N'" & GetDsValue(pDsDetail, "RefType", I) & "' And ITEMSUBCODE='BROKER1' ORDER BY A.PAY_DT Desc) where Stock_id=N'" & GetDsValue(pDsDetail, "RefType", I) & "'")
            ElseIf GetDsValue(pDsDetail, "ITEMSUBCODE", I) = "Broker2" Then
                cls00Connection.UpdateDataZW("update hpinvt01 set Br2_comm=(SELECT Round(SUM(A.COMMISSION),2) FROM HPVCMM01 A Inner Join " & vpSqlDatabase & ".DBO.m02PayvDet B On A.DocType='PAYV' And A.SourceSQLID=B.CODE WHERE A.Stock_ID=N'" & GetDsValue(pDsDetail, "RefType", I) & "' And ITEMSUBCODE='BROKER2'),Broker2=(SELECT TOP 1 B.SubType FROM HPVCMM01 A Inner Join " & vpSqlDatabase & ".DBO.m02PayvDet B On A.DocType='PAYV' And A.SourceSQLID=B.CODE WHERE A.Stock_ID=N'" & GetDsValue(pDsDetail, "RefType", I) & "' And ITEMSUBCODE='BROKER2' ORDER BY A.PAY_DT Desc) where Stock_id=N'" & GetDsValue(pDsDetail, "RefType", I) & "'")
            End If
        End If
    End Sub

    Public Sub VCMM_APIN(ByVal pDsHeader As DataSet, ByVal pDsDetail As DataSet, ByVal I As Integer)
        Dim dsTotalValueBase, dsIsExist As DataSet
        Dim TotalValueBase As Decimal = 0
        dsIsExist = cls00Connection.getDataSetZW("SELECT * FROM hpvcmm01 WHERE STOCK_ID='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "' and TYPE ='P' and SALESMAN ='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "SubType", I)) & "'")
        If dsIsExist.Tables(0).Rows.Count > 0 Then
            Dim remark As String = GetDsValue(dsIsExist, "Remark") '[jiancheng] 20131214 ST201312-144
            If GetDsValue(pDsDetail, "RefSQLID", I) = "" Or Val(GetDsValue(pDsDetail, "RefSQLID", I)) = 0 Then
                dsTotalValueBase = cls00Connection.getDataSet("select SUM(ISNULL(B.ValueBase,0)) as totalValueBase from m02Payv A,m02PayvDet B where  A.VoucherNumber=B.VoucherNumber AND A.PostStatus='P' AND B.RefType='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "' and B.ItemCode ='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "ItemCode", I)) & "' and B.SubType ='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "SubType", I)) & "' AND B.SubCode ='VECM'")
                TotalValueBase = Val(GetDsValue(dsTotalValueBase, "totalValueBase"))
                remark = remark & GetDsValue(pDsDetail, "Description", I)

                If GetDsValue(pDsDetail, "ItemCode", I) = "SALESCOM" Or GetDsValue(pDsDetail, "ItemCode", I) = "PURCOM" Then
                    cls00Connection.UpdateDataZW("update hpvcmm01 set Remark= '" & cls00Regional.String_Filter(Strings.Left(remark, 100)) & "' WHERE STOCK_ID='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "' and TYPE ='P' and SALESMAN ='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "SubType", I)) & "' and Journal_No='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "VoucherNumber")) & "'")
                Else
                    cls00Connection.UpdateDataZW("update hpvcmm01 set TTL_PAID=" & TotalValueBase & ", Remark= '" & cls00Regional.String_Filter(Strings.Left(remark, 100)) & "' WHERE STOCK_ID='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "' and TYPE ='P' and SALESMAN ='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "SubType", I)) & "' and Journal_No='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "VoucherNumber")) & "'")
                End If
            Else
                dsTotalValueBase = cls00Connection.getDataSet("select SUM(ISNULL(ValueBase,0)) as totalValueBase from m02PayvDet where SubCode='VECM' and RefSQLID=" & GetDsValue(pDsDetail, "RefSQLID", I))
                TotalValueBase = Format2Value(GetDsValue(dsTotalValueBase, "totalValueBase"))
                remark = remark & GetDsValue(pDsDetail, "Description", I)
                cls00Connection.UpdateDataZW("update hpvcmm01 set TTL_PAID=" & TotalValueBase & ", Remark= '" & cls00Regional.String_Filter(Strings.Left(remark, 100)) & "' where RowId=" & GetDsValue(pDsDetail, "RefSQLID", I))
            End If
        End If
    End Sub
    Public Sub UpdateFloorStockDate(ByVal refType As String, ByVal dateFrom As String, ByVal dateTo As String)

        Dim ds As New DataSet
        ds = cls00Connection.getDataSetZW("Select * From HPFLIN01 WHERE FLINID='" & cls00Regional.String_Filter(refType) & "'")
        Dim dsHPINVT01 As DataSet = cls00Connection.getDataSetZW("Select * From HPINVT01 where REG_NO='" & cls00Regional.String_Filter(GetDsValue(ds, "SECREF")) & "' and rev='" & cls00Regional.String_Filter(GetDsValue(ds, "rev")) & "'")
        If ds.Tables(0).Rows.Count > 0 Then
            If GetDsValue(dsHPINVT01, "flrAct_StartDate") = "" Then
                cls00Connection.UpdateDataZW("update HPINVT01 set flrAct_StartDate=" & cls00Regional.String_SQLDate(dateFrom) & " where REG_NO='" & cls00Regional.String_Filter(GetDsValue(ds, "SECREF")) & "' and rev='" & cls00Regional.String_Filter(GetDsValue(ds, "rev")) & "'")
            End If
            If GetDsValue(dsHPINVT01, "flrAct_EndDate") = "" Then
                cls00Connection.UpdateDataZW("update HPINVT01 set flrAct_EndDate=" & cls00Regional.String_SQLDate(dateTo) & " where REG_NO='" & cls00Regional.String_Filter(GetDsValue(ds, "SECREF")) & "' and rev='" & cls00Regional.String_Filter(GetDsValue(ds, "rev")) & "'")
            End If
        End If
    End Sub

    Public Sub pSO_LoanInfo_PostTo_StockMaster(ByVal vStock_id As String)
        Dim ds As New DataSet
        ds = cls00Connection.getDataSetZW("SELECT Sell_FinLoan,LoanRate,FinCo,LoanPeriod FROM hpquote01 where stockid='" & cls00Regional.String_Filter(vStock_id) & "' and Status ='C' ")
        If RowCount(ds) > 0 Then
            If cls00Connection.UpdateDataZW("update HPINVT01 set  SalesAmount=" & Val(GetDsValue(ds, "Sell_FinLoan")) & " , SalesInterestRate=" & Val(GetDsValue(ds, "LoanRate")) & ", SalesFinCo='" & GetDsValue(ds, "FinCo") & "' ,LoanPeriod=" & Val(GetDsValue(ds, "LoanPeriod")) & " where stock_id='" & cls00Regional.String_Filter(vStock_id) & "' ") = False Then
                MsgBox("Update Error ! ")
            End If
        End If
        ds.Clear()
        ds.Dispose()
    End Sub

    Public Sub pGeneratePAFromAP(ByVal dsHeader As DataSet, ByVal dsDet As DataSet, ByVal i As Integer, ByVal pAction As String)
        If RowCount(dsHeader) <= 0 Then Exit Sub
        If RowCount(dsDet) <= 0 Then Exit Sub
        If pAction = "U" Then
            Dim intSqlCode As Integer
            Dim dsInvt As New DataSet
            dsInvt = cls00Connection.getDataSetZW("select code from hpinvt01 where Stock_id='" & cls00Regional.String_Filter(GetDsValue(dsDet, "SourceRefSQL", i)) & "'")
            If RowCount(dsInvt) > 0 Then
                intSqlCode = GetDsValue(dsInvt, "code")
            Else
                intSqlCode = cls05VT.InitSqlCode4hpINVT01("HPINVT01", "Pur_Agmt", "EntryStaff", vpStaffId, vpConnStrZW)
            End If
            dsInvt.Dispose()
            If intSqlCode = 0 Then Exit Sub

            Dim stockID, pur_agmt, regNo, rev As String
            stockID = "000001"
            Dim dsStock As New DataSet
            dsStock = cls00Connection.getDataSetZW("SELECT stock_id FROM hpcompvs" & vpScreenType & "")
            If RowCount(dsStock) > 0 Then
                stockID = Strings.Right("000000" + Trim(Str(GetDsValue(dsStock, "stock_id"))), 6)
                cls00Connection.UpdateDataZW("update hpcompvs" & vpScreenType & " set stock_id=stock_id+1 ")
            End If
            dsStock.Dispose()

            cls00Connection.UpdateData("update m02PayableDet set WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(Windows.Forms.SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(Windows.Forms.SystemInformation.ComputerName, 25)) & "', RefType='" & cls00Regional.String_Filter(stockID) & "',SourceRefSQL=" & intSqlCode & " where code=" & GetDsValue(dsDet, "code", i))

            If IsDate(GetDsValue(dsHeader, "SalesDate")) Then
                pur_agmt = cls00DocControl.DocControl_Add("PAAG", 6, Format(CDate(GetDsValue(dsHeader, "SalesDate")), "yyyyMM"))
            Else
                pur_agmt = cls00DocControl.DocControl_Add("PAAG", 6, Format(Today, "yyyyMM"))
            End If


            regNo = Strings.Left(GetDsValue(dsDet, "CostCode", i).Substring(0, GetDsValue(dsDet, "CostCode", i).IndexOf(" - ")), 12)
            rev = Strings.Left(GetDsValue(dsDet, "CostCode", i).Substring(GetDsValue(dsDet, "CostCode", i).IndexOf(" - ") + 3), 3)

            cls00Connection.UpdateDataZW("update hpinvt01 set Status='O', stock_id='" & cls00Regional.String_Filter(stockID) & "',Pur_agmt='" & cls00Regional.String_Filter(pur_agmt) & "',  Pur_dt= " & cls00Regional.String_SQLDate(GetDsValue(dsHeader, "SalesDate")) & " ,pur_type='NM',Seller_ic='" & Strings.Left(cls00Regional.String_Filter(GetDsValue(dsHeader, "CustCode")), 20) & "',REG_NO='" & regNo & "',rev='" & rev & "',PaOrigCurrency='" & Strings.Left(cls00Regional.String_Filter(GetDsValue(dsHeader, "Currency")), 20) & "',PaExchangeRate=" & Val(GetDsValue(dsHeader, "ExchangeRate")) & ",Pur_Inv='" & Strings.Left(cls00Regional.String_Filter(GetDsValue(dsHeader, "VoucherNumber")), 25) & "' ,Pur_invdt=" & cls00Regional.String_SQLDate(GetDsValue(dsHeader, "SalesDate")) & " ,GST_mtd='" & Strings.Left(cls00Regional.String_Filter(GetDsValue(dsDet, "GST", i)), 2) & "',Pur_Ref='" & Strings.Left("APDET" & GetDsValue(dsDet, "code", i), 25) & "'  where code=" & intSqlCode)

            intSqlCode = cls05VT.InitSqlCode4hpvidt01("hpvidt01", "LASTADDEDITSTAFF", "ENTRYSTAFF", vpStaffId, vpConnStrZW)
            If intSqlCode = 0 Then Exit Sub
            cls00Connection.UpdateDataZW("update hpvidt01 set  stockid='" & cls00Regional.String_Filter(stockID) & "', SOURCEREF='" & cls00Regional.String_Filter("ZWPO:" & stockID) & "',sourcesqlid=" & GetDsValue(dsDet, "code", i) & ", Journal_No='" & Strings.Left(cls00Regional.String_Filter(GetDsValue(dsHeader, "VoucherNumber")), 25) & "',Journal_Dt=" & cls00Regional.String_SQLDate(GetDsValue(dsHeader, "SalesDate")) & " ,CostType='" & Strings.Left(cls00Regional.String_Filter(GetDsValue(dsDet, "ItemCode", i)), 10) & "',gst_type='" & Strings.Left(cls00Regional.String_Filter(GetDsValue(dsDet, "gst", i)), 10) & "',Gst_Rate=" & Val(GetDsValue(dsDet, "GstRate", i)) & " ,LedgerCode='" & Strings.Left(cls00Regional.String_Filter(GetDsValue(dsDet, "LedgerCode", i)), 10) & "' ,OAmount=" & Val(GetDsValue(dsDet, "ValueOriginal", i)) & " ,OGst_Amt=" & Val(GetDsValue(dsDet, "GstOriginal", i)) & " ,Amount=" & Val(GetDsValue(dsDet, "ValueBase", i)) & " ,Gst_Amt=" & Val(GetDsValue(dsDet, "Gstbase", i)) & ", SubCode='VEIP',Remark='" & Strings.Left(cls00Regional.String_Filter(GetDsValue(dsDet, "Description", i)), 200) & "'   where [UNIQUE]=" & intSqlCode)
        ElseIf pAction = "R" Then
            cls00Connection.UpdateDataZW("update hpinvt01 set Status='V' where Stock_id='" & cls00Regional.String_Filter(GetDsValue(dsDet, "SourceRefSQL", i)) & "'")
            cls00Connection.UpdateDataZW("delete from hpvidt01 where SOURCEREF='ZWPO:' + LTRIM(RTRIM(STOCKID)) and sourcesqlid=" & GetDsValue(dsDet, "code", i))
        End If
    End Sub

    Public Sub pUpdateVSBroker(ByVal pRefType As String, ByVal pSubType As String, ByVal pValueBase As Decimal)
        Try
            pUpdateVSBroker(pRefType, pSubType, pValueBase, True)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub pUpdateVSBroker(ByVal pRefType As String, ByVal pSubType As String, ByVal pValueBase As Decimal, ByVal pPrompt As Boolean)
        Try
            Dim dsInvt As New DataSet
            dsInvt = cls00Connection.getDataSetZW("select * from hpinvt01 where STOCK_ID='" & cls00Regional.String_Filter(pRefType) & "' ")
            If RowCount(dsInvt) <= 0 Then
                dsInvt.Dispose()
                Exit Sub
            End If
            Dim pBroker As String = ""
            If GetDsValue(dsInvt, "Broker1").Trim = "" Or GetDsValue(dsInvt, "Broker1").ToLower = pSubType.ToLower Then
                pBroker = "Broker1"
            ElseIf GetDsValue(dsInvt, "Broker2").Trim = "" Or GetDsValue(dsInvt, "Broker2").ToLower = pSubType.ToLower Then
                pBroker = "Broker2"
            Else
                If pPrompt Then
                    MsgBox("Cannot Update Broker Commission, the broker is more than 2")
                End If
            End If
            If pBroker <> "" Then
                Dim baseValue As Decimal = 0
                Dim dsTemp As New DataSet
                dsTemp = cls00Connection.getDataSet("select sum(B.ValueBase) as TotalValueBase  from m02Payv A inner join m02PayvDet B on A.VoucherNumber=B.VoucherNumber where A.postStatus='P' and B.refType='" & cls00Regional.String_Filter(pRefType) & "' and  B.ItemCode='BRCOMM' and B.SubType='" & cls00Regional.String_Filter(pSubType) & "'")
                If RowCount(dsTemp) > 0 Then baseValue = baseValue + Val(GetDsValue(dsTemp, "TotalValueBase"))
                dsTemp = cls00Connection.getDataSet("select sum(B.ValueBase) as TotalValueBase  from m02Recv A inner join m02RecvDet B on A.VoucherNumber=B.VoucherNumber where A.postStatus='P' and B.refType='" & cls00Regional.String_Filter(pRefType) & "' and  B.ItemCode='BRCOMM' and B.SubType='" & cls00Regional.String_Filter(pSubType) & "'")
                If RowCount(dsTemp) > 0 Then baseValue = baseValue - Val(GetDsValue(dsTemp, "TotalValueBase"))
                dsTemp = cls00Connection.getDataSet("select sum(B.ValueBase) as TotalValueBase  from m02Payable A inner join m02PayableDet B on A.VoucherNumber=B.VoucherNumber where A.postStatus='P' and B.refType='" & cls00Regional.String_Filter(pRefType) & "' and  B.ItemCode='BRCOMM' and B.SubType='" & cls00Regional.String_Filter(pSubType) & "'")
                If RowCount(dsTemp) > 0 Then baseValue = baseValue + Val(GetDsValue(dsTemp, "TotalValueBase"))
                dsTemp = cls00Connection.getDataSet("select sum(B.ValueBase) as TotalValueBase  from m02Sales A inner join m02SalesDet B on A.VoucherNumber=B.VoucherNumber where A.postStatus='P' and B.refType='" & cls00Regional.String_Filter(pRefType) & "' and  B.ItemCode='BRCOMM' and B.SubType='" & cls00Regional.String_Filter(pSubType) & "'")
                If RowCount(dsTemp) > 0 Then baseValue = baseValue - Val(GetDsValue(dsTemp, "TotalValueBase"))
                dsTemp.Dispose()
                Select Case pBroker
                    Case "Broker1"
                        cls00Connection.UpdateDataZW("update hpinvt01 set Broker1='" & Strings.Left(cls00Regional.String_Filter(pSubType), 10) & "',Br1_comm=" & Math.Round(baseValue, 2, MidpointRounding.AwayFromZero) & ",BR1_PAID=" & Math.Round(baseValue, 2, MidpointRounding.AwayFromZero) & "    where STOCK_ID='" & cls00Regional.String_Filter(pRefType) & "'")
                    Case "Broker2"
                        cls00Connection.UpdateDataZW("update hpinvt01 set Broker2='" & Strings.Left(cls00Regional.String_Filter(pSubType), 10) & "',Br2_comm=" & Math.Round(baseValue, 2, MidpointRounding.AwayFromZero) & ",BR2_PAID=" & Math.Round(baseValue, 2, MidpointRounding.AwayFromZero) & "    where STOCK_ID='" & cls00Regional.String_Filter(pRefType) & "'")
                End Select
            End If
            dsInvt.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub pCalculateEstFloorInt(ByVal FloorAmt As Decimal, ByVal StartDate As String, ByVal IntRate As String, ByVal Code As Integer)
        If IsDate(StartDate) = False Then Exit Sub
        If Val(IntRate) = 0 Then Exit Sub

        Dim interest As Decimal = 0
        Dim diffDays As Decimal = DateDiff(DateInterval.DayOfYear, CDate(StartDate), Now) + 1

        interest = diffDays * IntRate * 0.01 * FloorAmt

        Dim sql As String = "Update hpinvt01 set EstFloorInterest = " & interest & " where code = " & Code
        cls00Connection.UpdateDataZW(sql)
    End Sub

    Private Sub pGenerateOffsetVESLOnSales(dsHPINVT01 As DataSet, VOUCHERNUMBER As String)
        Dim invoiceDate = cls00Common.pGetFiledValue("m02Sales", "salesDate", "vouchernumber", VOUCHERNUMBER, vpConnStr)
        If IsDate(invoiceDate) Then
            invoiceDate = CDate(invoiceDate).ToString("yyyy-MM-dd")
        Else
            invoiceDate = Now.ToString("yyyy-MM-dd")
        End If
        Dim sql = " select sum(AMOUNT) as SumAmount, STOCK_ID, CostType from hpvpts01 where SubCode='VESL' and JOURNAL_DT<= '" & invoiceDate & "' and Stock_ID='" & GetDsValue(dsHPINVT01, "STOCK_ID") & "' group by STOCK_ID, CostType"
        Dim ds = cls00Connection.getDataSetZW(sql)
        Dim amount = Format2Value(GetDsValue(ds, "SumAmount")) * -1
        If Format2Value(GetDsValue(ds, "SumAmount")) <= 0 Then
            Exit Sub
        End If
        Dim intSqlCodeDetail As Integer = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
        If intSqlCodeDetail <> 0 Then
            If DBSetNull2Zero("m02SalesDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
            Dim RefType = "ZWSA:" & GetDsValue(dsHPINVT01, "STOCK_ID")
            Dim ItemCode = GetDsValue(ds, "CostType")
            Dim CostCode = GetDsValue(dsHPINVT01, "Reg_no") & " - " & GetDsValue(dsHPINVT01, "Rev")
            Dim ItemSubCode = ""
            Dim Description = "VEHICLE TRADE: SALES CONTRA VESL"

            Call cls02GL.UpdateHeader(VOUCHERNUMBER, "ARIN") ' to update details sum amount to header
            Dim invoiceAmount = Format2Value(cls00Common.pGetFiledValue("m02Sales", "ValueBase", "vouchernumber", VOUCHERNUMBER, vpConnStr))
            If Math.Abs(amount) > invoiceAmount Then
                amount = invoiceAmount * -1
            End If
            Dim LedgerCode = cls00Common.pGetFiledValue("HPCTYP88", "LEDGERCODE", "type", GetDsValue(ds, "CostType"), vpConnStrZW88)
            Dim SubLedgerCode = cls00Common.pGetFiledValue("HPCTYP88", "SubLedger", "type", GetDsValue(ds, "CostType"), vpConnStrZW88)
            Dim GST = Format2Value(cls00Common.pGetFiledValue("HPCTYP88", "Gst", "type", GetDsValue(ds, "CostType"), vpConnStrZW88))
            Dim GSTRate = Format2Value(cls00Common.pGetFiledValue("m01TaxType", "TaxRatePct", "TaxType", GST, vpConnStr))
            If cls02Sales.pSalesDetails_InsertRecords(0, VOUCHERNUMBER, "", "VESL", LedgerCode, SubLedgerCode, "", RefType, GST, 0, 1, vppCurrAr, 1, "", amount, amount, 0, amount, GSTRate * 0.01 * amount, GSTRate * 0.01 * amount, amount, amount, 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", CostCode, ItemCode, "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now.Date, Now.Date, vpStaffId, 0, intSqlCodeDetail) = False Then
                MsgBox("Generate SALES Detail Error!")
            Else
                cls00Connection.UpdateData("UPDATE M02SALESDET SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(Windows.Forms.SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(Windows.Forms.SystemInformation.ComputerName, 25)) & "', ItemSubCode='" & cls00Regional.String_Filter(ItemSubCode) & "' WHERE CODE=" & intSqlCodeDetail)
            End If
        End If
        ds.Dispose()
    End Sub
    Private Sub pGenerateOffsetVEPUOnPayable(dsHPINVT01 As DataSet, VOUCHERNUMBER As String)
        Dim invoiceDate = cls00Common.pGetFiledValue("m02Payable", "salesDate", "vouchernumber", VOUCHERNUMBER, vpConnStr)
        If IsDate(invoiceDate) Then
            invoiceDate = CDate(invoiceDate).ToString("yyyy-MM-dd")
        Else
            invoiceDate = Now.ToString("yyyy-MM-dd")
        End If
        Dim sql = " select sum(AMOUNT) as SumAmount, STOCK_ID, CostType from hpvpts01 where SubCode='VEPU' and JOURNAL_DT<= '" & invoiceDate & "' and Stock_ID='" & GetDsValue(dsHPINVT01, "STOCK_ID") & "' group by STOCK_ID, CostType"
        Dim ds = cls00Connection.getDataSetZW(sql)
        Dim amount = Format2Value(GetDsValue(ds, "SumAmount")) * -1
        If Format2Value(GetDsValue(ds, "SumAmount")) <= 0 Then
            Exit Sub
        End If
        Dim intSqlCodeDetail As Integer = cls02Sales.InitSqlCode("m02PayableDet", "RefType", "StaffId", vpStaffId, vpConnStr)
        If intSqlCodeDetail <> 0 Then
            If DBSetNull2Zero("m02PayableDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
            Dim RefType = "ZWPA:" & GetDsValue(dsHPINVT01, "STOCK_ID")
            Dim ItemCode = GetDsValue(ds, "CostType")
            Dim CostCode = GetDsValue(dsHPINVT01, "Reg_no") & " - " & GetDsValue(dsHPINVT01, "Rev")
            Dim ItemSubCode = ""
            Dim Description = "VEHICLE TRADE: PAYABLE CONTRA VEPU"

            Call cls02GL.UpdateHeader(VOUCHERNUMBER, "APIN") ' to update details sum amount to header
            Dim invoiceAmount = Format2Value(cls00Common.pGetFiledValue("m02Payable", "ValueBase", "vouchernumber", VOUCHERNUMBER, vpConnStr))
            If Math.Abs(amount) > invoiceAmount Then
                amount = invoiceAmount * -1
            End If
            Dim LedgerCode = cls00Common.pGetFiledValue("HPCTYP88", "LEDGERCODE", "type", GetDsValue(ds, "CostType"), vpConnStrZW88)
            Dim SubLedgerCode = cls00Common.pGetFiledValue("HPCTYP88", "SubLedger", "type", GetDsValue(ds, "CostType"), vpConnStrZW88)
            Dim GST = Format2Value(cls00Common.pGetFiledValue("HPCTYP88", "Gst", "type", GetDsValue(ds, "CostType"), vpConnStrZW88))
            Dim GSTRate = Format2Value(cls00Common.pGetFiledValue("m01TaxType", "TaxRatePct", "TaxType", GST, vpConnStr))
            Dim gstAmount = GSTRate * 0.01 * amount
            If cls02Payable.pPayableDetails_InsertRecords(VOUCHERNUMBER, "", "", "", "VEPU", LedgerCode, SubLedgerCode, RefType, GST, 0, 1, vppCurrAr, 1, "", amount, amount, 0, amount, gstAmount, gstAmount, amount, amount, amount + gstAmount, amount + gstAmount, Description, "", "", "", "", "", CostCode, ItemCode, "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", "", "", "", "", "", vpStaffId, Now, Now, vpStaffId, "", ItemSubCode, intSqlCodeDetail, gstAmount, gstAmount) = False Then
                MsgBox("Generate PAYABLE Detail Error!")
            End If
        End If
        ds.Dispose()
    End Sub

#Region "Web Portal"
    Public Function pAPICheckVehicle(pMake As String, pModel As String, pType As String) As Boolean
        pAPICheckVehicle = False
        If vppWebPortalAPICheckMake = "Y" Then
            If pWebCheckMake(pMake) = False Then
                Exit Function
            End If
        End If
        If vppWebPortalAPICheckModel = "Y" Then
            'Currently no Model API
            'If pWebCheckModel(pModel) = False Then
            '    Exit Function
            'End If
        End If
        If vppWebPortalAPICheckVehicleType = "Y" Then
            If pWebCheckType(pType) = False Then
                Exit Function
            End If
        End If
        pAPICheckVehicle = True
    End Function
    Private Function pWebCheckMake(pMake As String) As Boolean
        pWebCheckMake = False
        Dim Title = "WEB PORTAL CHECK MAKE"
        Dim message = "SecretKey=" & vppWebPortalSecretKey & "&AccessID=" & vppWebPortalAccessID & ""
        Dim result = cls00Common.pWebRequest(vppWebPortalAPIBaseURL & "GetVehicleMake", "POST", message, encodingType:="UTF-8")
        Dim resultObj As Hashtable = New JavaScriptSerializer().Deserialize(Of Hashtable)(result)

        If resultObj("APIStatus")("Status").ToString().Equals("Success") Then
            Dim resultHT As New Hashtable(DirectCast(resultObj.Item("Result"), IDictionary))
            For i = 0 To resultHT.Count - 1
                If resultHT.Item("" & i & "").ToString.ToUpper = pMake.ToUpper Then
                    pWebCheckMake = True
                    Exit Function
                End If
            Next
            MsgBox("Vehicle Make does not exist in Database.", Title:=Title)
            Exit Function
        Else
            MsgBox("Fail to retrieve Vehicle Make data.", Title:=Title)
            Exit Function
        End If
    End Function
    Private Function pWebCheckModel(pModel As String) As Boolean
        pWebCheckModel = False
        Dim Title = "WEB PORTAL CHECK MODEL"
        Dim message = "SecretKey=" & vppWebPortalSecretKey & "&AccessID=" & vppWebPortalAccessID & ""
        Dim result = cls00Common.pWebRequest(vppWebPortalAPIBaseURL & "GetVehicleMake", "POST", message, encodingType:="UTF-8")
        Dim resultObj As Hashtable = New JavaScriptSerializer().Deserialize(Of Hashtable)(result)

        If resultObj("APIStatus")("Status").ToString().Equals("Success") Then
            Dim resultHT As New Hashtable(DirectCast(resultObj.Item("Result"), IDictionary))
            For i = 0 To resultHT.Count - 1
                If resultHT.Item("" & i & "").ToString.ToUpper = pModel.ToUpper Then
                    pWebCheckModel = True
                    Exit Function
                End If
            Next
            MsgBox("Vehicle Model does not exist in Database.", Title:=Title)
            Exit Function
        Else
            MsgBox("Fail to retrieve Vehicle Model data.", Title:=Title)
            Exit Function
        End If
    End Function
    Private Function pWebCheckType(pType As String) As Boolean
        pWebCheckType = False
        Dim Title = "WEB PORTAL CHECK VEHICLE TYPE"
        Dim message = "SecretKey=" & vppWebPortalSecretKey & "&AccessID=" & vppWebPortalAccessID & ""
        Dim result = cls00Common.pWebRequest(vppWebPortalAPIBaseURL & "GetVehicleType", "POST", message, encodingType:="UTF-8")
        Dim resultObj As Hashtable = New JavaScriptSerializer().Deserialize(Of Hashtable)(result)

        If resultObj("APIStatus")("Status").ToString().Equals("Success") Then
            Dim resultHT As New Hashtable(DirectCast(resultObj.Item("Result"), IDictionary))
            For i = 0 To resultHT.Count - 1
                If resultHT.Item("" & i & "").ToString.ToUpper = pType.ToUpper Then
                    pWebCheckType = True
                    Exit Function
                End If
            Next
            MsgBox("Vehicle Type does not exist in Database.", Title:=Title)
            Exit Function
        Else
            MsgBox("Fail to retrieve Vehicle Type data.", Title:=Title)
            Exit Function
        End If
    End Function
    Public Function pWebInsertVehicle(pStockID As String) As Boolean
        pWebInsertVehicle = False
        Dim Title = "WEB PORTAL INSERT VEHICLE"
        Try
            Dim strSql = "Select A.Stock_ID,A.Status HPStatus,A.Ask_Price,B.*,C.Descriptn from HPInvt01 A Inner Join " & vpSqlDatabaseZW88 & ".dbo.HPVehi88 B On A.Reg_No=B.Reg_No And A.Rev=B.Rev 
                        Left Join " & vpSqlDatabaseZW88 & ".dbo.hpvtyp88 C on B.Veh_Type=C.Type
                        Where A.Stock_ID='" & pStockID & "'"
            Using dsHPInvt = cls00Connection.getDataSetZW(strSql)
                If RowCount(dsHPInvt) > 0 Then
                    Dim veh As New Vehicle
                    veh.VehicleID = GetDsValue(dsHPInvt, "Stock_ID")
                    veh.SecretKey = vppWebPortalSecretKey
                    veh.AccessID = vppWebPortalAccessID
                    veh.RegNo = GetDsValue(dsHPInvt, "Reg_No")
                    veh.Make = GetDsValue(dsHPInvt, "Make")
                    veh.Model = GetDsValue(dsHPInvt, "Model")
                    veh.Capacity = GetDsValue(dsHPInvt, "Capacity")
                    veh.Year = GetDsValue(dsHPInvt, "Year")
                    veh.VehicleType = GetDsValue(dsHPInvt, "Descriptn")
                    veh.Transmission = GetDsValue(dsHPInvt, "Gear")
                    veh.Description = GetDsValue(dsHPInvt, "VehicleDesc")
                    veh.Mileage = GetDsValue(dsHPInvt, "Mileage")
                    veh.ImgBase64 = pGetImageB64(GetDsValue(dsHPInvt, "Reg_No"), GetDsValue(dsHPInvt, "Rev"))
                    veh.Variant = GetDsValue(dsHPInvt, "VehiVariant")
                    veh.Price = GetDsValue(dsHPInvt, "Ask_Price")
                    veh.Status = GetDsValue(dsHPInvt, "HPStatus")
                    veh.WebStatus = "1"
                    Dim message As String = New JavaScriptSerializer().Serialize(veh)

                    Dim result = cls00Common.pWebRequest(vppWebPortalAPIBaseURL & "NewVehicle", "POST", message, contentType:="application/json", encodingType:="UTF-8")
                    Dim resultObj As Hashtable = New JavaScriptSerializer().Deserialize(Of Hashtable)(result)

                    If resultObj("APIStatus")("Status").ToString().Equals("Success") Then
                        Dim resultHT As New Hashtable(DirectCast(resultObj.Item("Result"), IDictionary))
                        If Not resultHT.ContainsKey("WebID") Then
                            MsgBox(resultObj("APIStatus")("StatusRemark"), Title:=Title)
                            Exit Function
                        Else
                            cls00Connection.UpdateData("Update HPINVT01 set WebID='" & resultHT.Item("WebID") & "',PostPortalDate=Getdate() Where Stock_ID='" & pStockID & "'", vpConnStrZW)
                        End If
                    Else
                        MsgBox(resultObj("APIStatus")("StatusRemark"), Title:=Title)
                        Exit Function
                    End If
                    pWebInsertVehicle = True
                End If
            End Using
        Catch ex As Exception
            MsgBox("<z05VT.pWebInsertVehicle> " & ex.Message, Title:=Title)
        End Try
    End Function
    Public Function pWebUpdateVehicle(pStockID As String, pAction As String) As Boolean
        pWebUpdateVehicle = False
        Dim Title = "WEB PORTAL UPDATE VEHICLE INFO"
        Try
            Dim strSql = "Select A.Stock_ID,A.Status HPStatus,A.Ask_Price,A.WebID,B.*,C.Descriptn from HPInvt01 A Inner Join " & vpSqlDatabaseZW88 & ".dbo.HPVehi88 B On A.Reg_No=B.Reg_No And A.Rev=B.Rev 
                        Left Join " & vpSqlDatabaseZW88 & ".dbo.hpvtyp88 C on B.Veh_Type=C.Type
                        Where A.Stock_ID='" & pStockID & "'"
            Using dsHPInvt = cls00Connection.getDataSetZW(strSql)
                If RowCount(dsHPInvt) > 0 Then
                    Dim veh As New Vehicle
                    veh.WebID = GetDsValue(dsHPInvt, "WebID")
                    veh.SecretKey = vppWebPortalSecretKey
                    veh.AccessID = vppWebPortalAccessID
                    veh.RegNo = GetDsValue(dsHPInvt, "Reg_No")
                    veh.Make = GetDsValue(dsHPInvt, "Make")
                    veh.Model = GetDsValue(dsHPInvt, "Model")
                    veh.Capacity = GetDsValue(dsHPInvt, "Capacity")
                    veh.Year = GetDsValue(dsHPInvt, "Year")
                    veh.VehicleType = GetDsValue(dsHPInvt, "Descriptn")
                    veh.Transmission = GetDsValue(dsHPInvt, "Gear")
                    veh.Description = GetDsValue(dsHPInvt, "VehicleDesc")
                    veh.Mileage = GetDsValue(dsHPInvt, "Mileage")
                    veh.Variant = GetDsValue(dsHPInvt, "VehiVariant")
                    veh.Price = GetDsValue(dsHPInvt, "Ask_Price")
                    veh.Status = GetDsValue(dsHPInvt, "HPStatus")
                    If pAction = "R" Then
                        veh.WebStatus = "0"
                    Else
                        veh.WebStatus = "1"
                    End If

                    Dim message As String = New JavaScriptSerializer().Serialize(veh)

                    Dim result = cls00Common.pWebRequest(vppWebPortalAPIBaseURL & "UpdateVehicle", "POST", message, contentType:="application/json", encodingType:="UTF-8")
                    Dim resultObj As Hashtable = New JavaScriptSerializer().Deserialize(Of Hashtable)(result)

                    If resultObj("APIStatus")("Status").ToString().Equals("Success") Then
                        pWebUpdateVehicleImage(pStockID)
                        Dim resultHT As New Hashtable(DirectCast(resultObj.Item("Result"), IDictionary))
                        If Not resultHT.ContainsKey("WebID") Then
                            MsgBox(resultObj("APIStatus")("StatusRemark"), Title:=Title)
                            Exit Function
                        Else
                            cls00Connection.UpdateData("Update HPINVT01 set PostPortalDate=Getdate() Where Stock_ID='" & pStockID & "'", vpConnStrZW)
                        End If
                    Else
                        MsgBox(resultObj("APIStatus")("StatusRemark"), Title:=Title)
                        Exit Function
                    End If
                    pWebUpdateVehicle = True
                End If
            End Using
        Catch ex As Exception
            MsgBox("<z05VT.pWebUpdateVehicle> " & ex.Message, Title:=Title)
        End Try
    End Function

    Friend Function pWebUpdateVehicleImage(pStockID As String) As Boolean
        pWebUpdateVehicleImage = False
        Dim Title = "WEB PORTAL UPDATE VEHICLE IMAGE"
        Try
            Dim strSql = "Select A.Stock_ID,A.Status HPStatus,A.Ask_Price,A.WebID,B.*,C.Descriptn from HPInvt01 A Inner Join " & vpSqlDatabaseZW88 & ".dbo.HPVehi88 B On A.Reg_No=B.Reg_No And A.Rev=B.Rev 
                        Left Join " & vpSqlDatabaseZW88 & ".dbo.hpvtyp88 C on B.Veh_Type=C.Type
                        Where A.Stock_ID='" & pStockID & "'"
            Using dsHPInvt = cls00Connection.getDataSetZW(strSql)
                If RowCount(dsHPInvt) > 0 Then
                    Dim veh As New VehicleImage
                    veh.WebID = GetDsValue(dsHPInvt, "WebID")
                    veh.SecretKey = vppWebPortalSecretKey
                    veh.AccessID = vppWebPortalAccessID
                    veh.Reset = "1"
                    veh.ImgBase64 = pGetImageB64(GetDsValue(dsHPInvt, "Reg_No"), GetDsValue(dsHPInvt, "Rev"))

                    Dim message As String = New JavaScriptSerializer().Serialize(veh)
                    Dim result = cls00Common.pWebRequest(vppWebPortalAPIBaseURL & "UpdateVehicleImage", "POST", message, contentType:="application/json", encodingType:="UTF-8")
                    Dim resultObj As Hashtable = New JavaScriptSerializer().Deserialize(Of Hashtable)(result)

                    If resultObj("APIStatus")("Status").ToString().Equals("Success") Then
                        Dim resultHT As New Hashtable(DirectCast(resultObj.Item("Result"), IDictionary))
                        If Not resultHT.ContainsKey("WebID") Then
                            MsgBox(resultObj("APIStatus")("StatusRemark"), Title:=Title)
                            Exit Function
                        Else
                            cls00Connection.UpdateData("Update HPINVT01 set PostPortalDate=Getdate() Where Stock_ID='" & pStockID & "'", vpConnStrZW)
                        End If
                    Else
                        MsgBox(resultObj("APIStatus")("StatusRemark"), Title:=Title)
                        Exit Function
                    End If
                    pWebUpdateVehicleImage = True
                End If
            End Using
        Catch ex As Exception
            MsgBox("<z05VT.pWebUpdateVehicleImage> " & ex.Message, Title:=Title)
        End Try
    End Function

    Private Function pGetImageB64(pRegNo As String, pRev As String) As Dictionary(Of String, String)
        Dim Img64 As New Dictionary(Of String, String)
        Dim path = ""
        If Not vppPATHIMAGEZWVEHICLE.EndsWith("\") Then path = vppPATHIMAGEZWVEHICLE & "\"

        Dim root As New DirectoryInfo(path)
        Dim NoOfPics As Integer = 0
        For i = 0 To 7 'Total 8 pics in Zsoft
            Dim PicNo = ""
            Select Case i
                Case 0
                    PicNo = "A"
                Case 1
                    PicNo = "B"
                Case 2
                    PicNo = "C"
                Case 3
                    PicNo = "D"
                Case 4
                    PicNo = "E"
                Case 5
                    PicNo = "F"
                Case 6
                    PicNo = "G"
                Case 7
                    PicNo = "H"
            End Select
            Dim listfiles As FileInfo() = root.GetFiles(pRegNo & "-" & pRev & "-" & PicNo & "*")
            If listfiles.Length > 0 Then
                Dim strByte64 = ""
                Select Case listfiles.FirstOrDefault.Extension.ToUpper
                    Case ".JPEG", ".JPG"
                        strByte64 = "data:image/jpeg;base64,"
                    Case ".PNG"
                        strByte64 = "data:image/png;base64,"
                End Select
                strByte64 = strByte64 & Convert.ToBase64String(File.ReadAllBytes(listfiles.FirstOrDefault.FullName))
                strByte64 = strByte64.Replace("/", "\/")
                Img64.Add(NoOfPics.ToString, strByte64)
                NoOfPics += 1
            End If
        Next
        Return Img64
    End Function
#End Region

#Region "Web Portal ZWSG"
    Public Function pZWSGAPICheckVehicle(pMake As String, pModel As String, pType As String, Optional pPrompt As Boolean = True) As Boolean
        pZWSGAPICheckVehicle = False
        If vppZWSGWebPortalAPICheckMake = "Y" Then
            If pZWSGWebCheckMake(pMake, pPrompt) = False Then
                Exit Function
            End If
        End If
        If vppZWSGWebPortalAPICheckModel = "Y" Then
            If pZWSGWebCheckModel(pModel, pPrompt) = False Then
                Exit Function
            End If
        End If
        If vppZWSGWebPortalAPICheckVehicleType = "Y" Then
            If pZWSGWebCheckType(pType, pPrompt) = False Then
                Exit Function
            End If
        End If
        pZWSGAPICheckVehicle = True
    End Function
    Private Function pZWSGWebCheckMake(pMake As String, pPrompt As Boolean) As Boolean
        pZWSGWebCheckMake = False
        Dim Title = "WEB PORTAL CHECK MAKE"
        Dim res = pZWSGGetMakeID(pMake, pPrompt)
        If res = "NOMATCH" Then
            If pPrompt Then
                MsgBox("Vehicle Make does not exist in Database.", Title:=Title)
            End If
            Exit Function
        ElseIf res <> "" Then
            Return True
        End If
    End Function
    Private Function pZWSGGetMakeID(pMakeDesc As String, pPrompt As Boolean) As String
        pZWSGGetMakeID = ""
        Dim Title = "WEB PORTAL CHECK MAKE"
        Dim message = "SecretKey=" & vppZWSGWebPortalSecretKey & "&AccessID=" & vppZWSGWebPortalAccessID & ""
        Dim result = cls00Common.pWebRequest(vppZWSGWebPortalAPIBaseURL & "GetMake", "POST", message, encodingType:="UTF-8")
        Dim resultObj As Hashtable = New JavaScriptSerializer().Deserialize(Of Hashtable)(result)

        If resultObj("APIStatus")("Status").ToString().Equals("Success") Then
            Dim resultHT As New Hashtable(DirectCast(resultObj.Item("Result"), IDictionary))
            For i = 0 To resultHT.Count - 1
                If resultHT(i.ToString)("MakeDesc").ToString.ToUpper = pMakeDesc.ToUpper Then
                    Return resultHT(i.ToString)("MakeID").ToString
                End If
            Next
            Return "NOMATCH"
        Else
            If pPrompt Then
                MsgBox("Fail to retrieve Vehicle Make data.", Title:=Title)
            End If
            Exit Function
            End If
    End Function
    Private Function pZWSGWebCheckModel(pModel As String, pPrompt As Boolean) As Boolean
        pZWSGWebCheckModel = False
        Dim Title = "WEB PORTAL CHECK MODEL"
        Dim res = pZWSGGetModelID(pModel, pPrompt)
        If res = "NOMATCH" Then
            If pPrompt Then
                MsgBox("Vehicle Model does not exist in Database.", Title:=Title)
            End If
            Exit Function
        ElseIf res <> "" Then
            Return True
        End If
    End Function
    Private Function pZWSGGetModelID(pModelDesc As String, pPrompt As Boolean) As String
        pZWSGGetModelID = ""
        Dim Title = "WEB PORTAL CHECK MODEL"
        Dim message = "SecretKey=" & vppZWSGWebPortalSecretKey & "&AccessID=" & vppZWSGWebPortalAccessID & ""
        Dim result = cls00Common.pWebRequest(vppZWSGWebPortalAPIBaseURL & "GetModel", "POST", message, encodingType:="UTF-8")
        Dim resultObj As Hashtable = New JavaScriptSerializer().Deserialize(Of Hashtable)(result)

        If resultObj("APIStatus")("Status").ToString().Equals("Success") Then
            Dim resultHT As New Hashtable(DirectCast(resultObj.Item("Result"), IDictionary))
            For i = 0 To resultHT.Count - 1
                If resultHT(i.ToString)("ModelDesc").ToString.ToUpper = pModelDesc.ToUpper Then
                    Return resultHT(i.ToString)("ModelID").ToString
                End If
            Next
            Return "NOMATCH"
        Else
            If pPrompt Then
                MsgBox("Fail to retrieve Vehicle Model data.", Title:=Title)
            End If
            Exit Function
        End If
    End Function

    Private Function pZWSGWebCheckType(pType As String, pPrompt As Boolean) As Boolean
        pZWSGWebCheckType = False
        Dim Title = "WEB PORTAL CHECK MODEL"
        Dim res = pZWSGGetTypeID(pType, pPrompt)
        If res = "NOMATCH" Then
            If pPrompt Then
                MsgBox("Vehicle Type does not exist in Database.", Title:=Title)
            End If
            Exit Function
        ElseIf res <> "" Then
            Return True
        End If
    End Function
    Private Function pZWSGGetTypeID(pType As String, pPrompt As Boolean) As String
        pZWSGGetTypeID = ""
        Dim Title = "WEB PORTAL CHECK VEHICLE TYPE"
        Dim message = "SecretKey=" & vppZWSGWebPortalSecretKey & "&AccessID=" & vppZWSGWebPortalAccessID & ""
        Dim result = cls00Common.pWebRequest(vppZWSGWebPortalAPIBaseURL & "GetType", "POST", message, encodingType:="UTF-8")
        Dim resultObj As Hashtable = New JavaScriptSerializer().Deserialize(Of Hashtable)(result)

        If resultObj("APIStatus")("Status").ToString().Equals("Success") Then
            Dim resultHT As New Hashtable(DirectCast(resultObj.Item("Result"), IDictionary))
            For i = 0 To resultHT.Count - 1
                If resultHT(i.ToString)("VehTypeDesc").ToString.ToUpper = pType.ToUpper Then
                    Return resultHT(i.ToString)("VehTypeID").ToString
                End If
            Next
            Return "NOMATCH"
        Else
            If pPrompt Then
                MsgBox("Fail to retrieve Vehicle Type data.", Title:=Title)
            End If
            Exit Function
        End If
    End Function
    Public Function pZWSGWebInsertVehicle(pStockID As String) As Boolean
        pZWSGWebInsertVehicle = False
        Dim Title = "WEB PORTAL INSERT VEHICLE"
        Try
            Dim strSql = "Select A.Stock_ID,A.Status HPStatus,A.Ask_Price,A.AgrCost,A.SoldStatus,A.ZWSGWebID,B.*,C.Descriptn from HPInvt01 A Inner Join " & vpSqlDatabaseZW88 & ".dbo.HPVehi88 B On A.Reg_No=B.Reg_No And A.Rev=B.Rev 
                        Left Join " & vpSqlDatabaseZW88 & ".dbo.hpvtyp88 C on B.Veh_Type=C.Type
                        Where A.Stock_ID='" & pStockID & "'"
            Using dsHPInvt = cls00Connection.getDataSetZW(strSql)
                If RowCount(dsHPInvt) > 0 Then
                    Dim veh As New ZWSGVehicle
                    pPopulateZWSGVeh(veh, dsHPInvt, "A")
                    Dim message As String = New JavaScriptSerializer().Serialize(veh)

                    Dim result = cls00Common.pWebRequest(vppZWSGWebPortalAPIBaseURL & "NewVehicle", "POST", message, contentType:="application/json", encodingType:="UTF-8")
                    Dim resultObj As Hashtable = New JavaScriptSerializer().Deserialize(Of Hashtable)(result)

                    If resultObj("APIStatus")("Status").ToString().Equals("Success") Then
                        Dim resultHT As New Hashtable(DirectCast(resultObj.Item("Result"), IDictionary))
                        If Not resultHT.ContainsKey("VehicleID") Then
                            MsgBox(resultObj("APIStatus")("StatusRemark"), Title:=Title)
                            Exit Function
                        Else
                            cls00Connection.UpdateData("Update HPINVT01 set ZWSGWebID='" & resultHT.Item("VehicleID") & "',ZWSGPostPortalDate=Getdate() Where Stock_ID='" & pStockID & "'", vpConnStrZW)
                        End If
                    Else
                        MsgBox(resultObj("APIStatus")("StatusRemark"), Title:=Title)
                        Exit Function
                    End If
                    pZWSGWebInsertVehicle = True
                End If
            End Using
        Catch ex As Exception
            MsgBox("<z05VT.pZWSGWebInsertVehicle> " & ex.Message, Title:=Title)
        End Try
    End Function
    Public Function pZWSGWebUpdateVehicle(pStockID As String, pAction As String) As Boolean
        pZWSGWebUpdateVehicle = False
        Dim Title = "WEB PORTAL UPDATE VEHICLE INFO"
        Try
            Dim strSql = "Select A.Stock_ID,A.Status HPStatus,A.Ask_Price,A.WebID,A.AgrCost,A.ZWSGWebID,B.*,C.Descriptn from HPInvt01 A Inner Join " & vpSqlDatabaseZW88 & ".dbo.HPVehi88 B On A.Reg_No=B.Reg_No And A.Rev=B.Rev 
                        Left Join " & vpSqlDatabaseZW88 & ".dbo.hpvtyp88 C on B.Veh_Type=C.Type
                        Where A.Stock_ID='" & pStockID & "'"
            Using dsHPInvt = cls00Connection.getDataSetZW(strSql)
                If RowCount(dsHPInvt) > 0 Then
                    Dim veh As New ZWSGVehicle
                    pPopulateZWSGVeh(veh, dsHPInvt, pAction)

                    Dim message As String = New JavaScriptSerializer().Serialize(veh)

                    Dim result = cls00Common.pWebRequest(vppZWSGWebPortalAPIBaseURL & "UpdateVehicle", "POST", message, contentType:="application/json", encodingType:="UTF-8")
                    Dim resultObj As Hashtable = New JavaScriptSerializer().Deserialize(Of Hashtable)(result)

                    If resultObj("APIStatus")("Status").ToString().Equals("Success") Then
                        'pZWSGWebUpdateVehicleImage(pStockID)
                        Dim resultHT As New Hashtable(DirectCast(resultObj.Item("Result"), IDictionary))
                        If Not resultHT.ContainsKey("VehicleID") Then
                            MsgBox(resultObj("APIStatus")("StatusRemark"), Title:=Title)
                            Exit Function
                        Else
                            cls00Connection.UpdateData("Update HPINVT01 set ZWSGPostPortalDate=Getdate() Where Stock_ID='" & pStockID & "'", vpConnStrZW)
                        End If
                    Else
                        MsgBox(resultObj("APIStatus")("StatusRemark"), Title:=Title)
                        Exit Function
                    End If
                    pZWSGWebUpdateVehicle = True
                End If
            End Using
        Catch ex As Exception
            MsgBox("<z05VT.pZWSGWebUpdateVehicle> " & ex.Message, Title:=Title)
        End Try
    End Function
    Private Sub pPopulateZWSGVeh(ByRef pVeh As ZWSGVehicle, pDsInvt As DataSet, pAction As String)
        pVeh.SecretKey = vppZWSGWebPortalSecretKey
        pVeh.AccessID = vppZWSGWebPortalAccessID
        If GetDsValue(pDsInvt, "ZWSGWebID") <> "" Then
            pVeh.VehicleID = GetDsValue(pDsInvt, "ZWSGWebID")
        End If
        Dim VehSt = ""
        Select Case GetDsValue(pDsInvt, "HPStatus").ToUpper
            Case "O"
                VehSt = "I"
            Case "P"
                VehSt = "A"
            Case "V"
                VehSt = "V"
            Case Else
                If GetDsValue(pDsInvt, "SoldStatus").ToUpper = "S" Then
                    VehSt = "S"
                End If
        End Select
        pVeh.VehStatus = VehSt
        If pAction.ToUpper <> "R" Then
            pVeh.ViewStatus = "V"
        Else
            pVeh.ViewStatus = "N"
        End If
        pVeh.VehicleRegNo = GetDsValue(pDsInvt, "Reg_No")
        pVeh.VehicleRevNo = GetDsValue(pDsInvt, "Rev")
        pVeh.VehicleEngineNo = GetDsValue(pDsInvt, "ENGINE_NO")
        pVeh.VehicleChasisNo = GetDsValue(pDsInvt, "CHASIS_NO")
        pVeh.VehicleCapacityCC = Format2Value(GetDsValue(pDsInvt, "Capacity"))
        pVeh.DealerID = vppZWSGWebPortalDealerID
        'pVeh.DealerRefID = ""
        'pVeh.DealerStaffID = ""
        'pVeh.DealerPurRef = ""
        'pVeh.DealerPurDateTime = Format(Now, "yyyy-MM-dd HH:mm:ss")
        pVeh.DealerPurValue = Format2Value(GetDsValue(pDsInvt, "AgrCost"))
        'pVeh.DealerSoldRef = "A"
        'pVeh.DealerSoldScrapRefDateTime = Format(Now, "yyyy-MM-dd HH:mm:ss")
        'pVeh.DealerSoldScrapValue = 0

        pVeh.MakeID = pZWSGGetMakeID(GetDsValue(pDsInvt, "Make"), False)
        pVeh.ModelID = pZWSGGetModelID(GetDsValue(pDsInvt, "Model"), False)
        pVeh.VehTypeID = GetDsValue(pDsInvt, "Descriptn")
        pVeh.GearType = If(GetDsValue(pDsInvt, "Gear").ToLower Like "*auto*", "A", "M")
        pVeh.FuelType = pGetFuelType(GetDsValue(pDsInvt, "propell"))
        pVeh.VehCondition = If(GetDsValue(pDsInvt, "new_Used") = "N", "New", "Used")
        If IsDate(GetDsValue(pDsInvt, "reg_dt")) Then
            pVeh.RegDate = Format(CDate(GetDsValue(pDsInvt, "reg_dt")), "yyyy-MM-dd")
        End If
        pVeh.RegYear = GetDsValue(pDsInvt, "Year")
        pVeh.Mileage = Format2Value(GetDsValue(pDsInvt, "Mileage"))
        pVeh.NoOfTransfer = Format2Value(GetDsValue(pDsInvt, "owner")) - 1
        If IsDate(GetDsValue(pDsInvt, "coe_dt")) Then
            pVeh.COEEndDate = Format(CDate(GetDsValue(pDsInvt, "coe_dt")), "yyyy-MM-dd")
        End If
        If IsDate(GetDsValue(pDsInvt, "reg_dt")) Then
            pVeh.COEStartDate = Format(CDate(GetDsValue(pDsInvt, "reg_dt")), "yyyy-MM-dd")
        End If
        If IsDate(GetDsValue(pDsInvt, "parf_dt")) Then
            pVeh.PARFEndDate = Format(CDate(GetDsValue(pDsInvt, "parf_dt")), "yyyy-MM-dd")
        End If
        'pVeh.ImgBase64 = pGetImageB64(GetDsValue(pDsInvt, "Reg_No"), GetDsValue(pDsInvt, "Rev"))
    End Sub
    Friend Function pZWSGWebUpdateVehicleImage(pStockID As String) As Boolean
        pZWSGWebUpdateVehicleImage = False
        Dim Title = "WEB PORTAL UPDATE VEHICLE IMAGE"
        Try
            Dim strSql = "Select A.Stock_ID,A.Status HPStatus,A.Ask_Price,A.ZWSGWebID,B.*,C.Descriptn from HPInvt01 A Inner Join " & vpSqlDatabaseZW88 & ".dbo.HPVehi88 B On A.Reg_No=B.Reg_No And A.Rev=B.Rev 
                        Left Join " & vpSqlDatabaseZW88 & ".dbo.hpvtyp88 C on B.Veh_Type=C.Type
                        Where A.Stock_ID='" & pStockID & "'"
            Using dsHPInvt = cls00Connection.getDataSetZW(strSql)
                If RowCount(dsHPInvt) > 0 Then
                    Dim veh As New ZWSGVehicleImage
                    veh.VehicleID = GetDsValue(dsHPInvt, "ZWSGWebID")
                    veh.SecretKey = vppZWSGWebPortalSecretKey
                    veh.AccessID = vppZWSGWebPortalAccessID
                    veh.Reset = "1"
                    veh.ImgBase64 = pGetImageB64(GetDsValue(dsHPInvt, "Reg_No"), GetDsValue(dsHPInvt, "Rev"))

                    Dim message As String = New JavaScriptSerializer().Serialize(veh)
                    Dim result = cls00Common.pWebRequest(vppZWSGWebPortalAPIBaseURL & "UpdateVehicleImage", "POST", message, contentType:="application/json", encodingType:="UTF-8")
                    Dim resultObj As Hashtable = New JavaScriptSerializer().Deserialize(Of Hashtable)(result)

                    If resultObj("APIStatus")("Status").ToString().Equals("Success") Then
                        Dim resultHT As New Hashtable(DirectCast(resultObj.Item("Result"), IDictionary))
                        If Not resultHT.ContainsKey("VehicleID") Then
                            MsgBox(resultObj("APIStatus")("StatusRemark"), Title:=Title)
                            Exit Function
                        Else
                            cls00Connection.UpdateData("Update HPINVT01 set ZWSGPostPortalDate=Getdate() Where Stock_ID='" & pStockID & "'", vpConnStrZW)
                        End If
                    Else
                        MsgBox(resultObj("APIStatus")("StatusRemark"), Title:=Title)
                        Exit Function
                    End If
                    pZWSGWebUpdateVehicleImage = True
                End If
            End Using
        Catch ex As Exception
            MsgBox("<z05VT.pZWSGWebUpdateVehicleImage> " & ex.Message, Title:=Title)
        End Try
    End Function

    Private Function pGetFuelType(pFuelType As String) As String
        pGetFuelType = ""
        Select Case pFuelType.ToUpper
            Case "PETROL"
                pGetFuelType = "PE"
            Case "DIESEL"
                pGetFuelType = "DI"
            Case "CNG"

            Case "ELECT"
                pGetFuelType = "EV"
            Case "OTHERS"

        End Select
    End Function
#End Region
End Class

Public Class Vehicle
    Public Property SecretKey As String
    Public Property AccessID As String
    Public Property WebID As String
    Public Property VehicleID As String
    Public Property RegNo As String
    Public Property Make As String
    Public Property Model As String
    Public Property Capacity As String
    Public Property Year As String
    Public Property VehicleType As String
    Public Property Transmission As String
    Public Property Description As String
    Public Property Mileage As String
    Public Property [Variant] As String
    Public Property Price As String
    Public Property Status As String
    Public Property WebStatus As String
    Public Property ImgBase64 As Dictionary(Of String, String)
End Class
Public Class ZWSGVehicle
    Public Property SecretKey As String
    Public Property AccessID As String
    Public Property VehicleID As String
    Public Property VehStatus As String
    Public Property ViewStatus As String
    Public Property VehicleRegNo As String
    Public Property VehicleRevNo As String
    Public Property VehicleEngineNo As String
    Public Property VehicleChasisNo As String
    Public Property VehicleCapacityCC As Integer
    Public Property DealerID As String
    Public Property DealerRefID As String
    Public Property DealerStaffID As String
    Public Property DealerPurRef As String
    Public Property DealerPurDateTime As String
    Public Property DealerPurValue As Decimal
    Public Property DealerSoldRef As String
    Public Property DealerSoldScrapRefDateTime As String
    Public Property DealerSoldScrapValue As Decimal
    Public Property MakeID As String
    Public Property ModelID As String
    Public Property VehTypeID As String
    Public Property GearType As String
    Public Property FuelType As String
    Public Property VehCondition As String
    Public Property RegDate As String
    Public Property RegYear As String
    Public Property Mileage As Decimal
    Public Property NoOfTransfer As Integer
    Public Property COEStartDate As String
    Public Property COEEndDate As String
    Public Property PARFEndDate As String
    Public Property ImgURLs As String
    Public Property ImgBase64 As Dictionary(Of String, String)
End Class

Public Class VehicleImage
    Public Property SecretKey As String
    Public Property AccessID As String
    Public Property WebID As String
    Public Property Reset As String
    Public Property ImgBase64 As Dictionary(Of String, String)
End Class

Public Class ZWSGVehicleImage
    Public Property SecretKey As String
    Public Property AccessID As String
    Public Property VehicleID As String
    Public Property Reset As String
    Public Property ImgBase64 As Dictionary(Of String, String)
End Class
