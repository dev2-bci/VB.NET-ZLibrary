Imports System.Data.SqlClient
Imports Z02Sales
Imports Z02Payable
Public Class z05FT
    'finish
    Public Sub VHP01_HPVCOS81_UPDATE(ByVal vAction As String, ByVal pDsHeader As DataSet, ByVal pDsDetail As DataSet, ByVal i As Integer, ByVal vModule As String)
        Try
            Dim dsTemp As DataSet
            Dim dsTemp1 As DataSet
            dsTemp = cls00Connection.getDataSet("Select SECREF , Rev From HPFLIN01 Where FLINID='" & GetDsValue(pDsDetail, "RefType", i) & "'", vpConnStrZW)
            dsTemp1 = cls00Connection.getDataSet("Select  stock_id From HPINVT01 Where Reg_NO='" & GetDsValue(dsTemp, "SECREF") & "' and rev='" & GetDsValue(dsTemp, "REV") & "'", vpConnStrZW)


            Dim cvalue As Double = 0, gst_amt As Double = 0
            Dim vRsStr As String
            If vAction = "R" Then
                vRsStr = "DELETE FROM hpvcos01 WHERE  sourcesqlid = '" & GetDsValue(pDsDetail, "Code", i) & "'"
            Else

                If vModule = "RECV" Or vModule = "ARIN" Then
                    gst_amt = Format2Value(GetDsValue(pDsDetail, "GstOriginal", i)) * (-1)
                    cvalue = Format2Value(GetDsValue(pDsDetail, "ValueOriginal", i)) * (-1)
                Else
                    gst_amt = Format2Value(GetDsValue(pDsDetail, "GstOriginal", i))
                    cvalue = Format2Value(GetDsValue(pDsDetail, "ValueOriginal", i))
                End If
                Dim strSysPrefix As String = New Random().Next
                strSysPrefix = Strings.Left(strSysPrefix, 10)

                If RowCount(dsTemp) <= 0 Then Exit Sub
                vRsStr = "Insert into hpvcos01 (" &
                                " stock_id , " &
                                " entry_no , " &
                                " entry_dt, " &
                                " costtype , " &
                                " vendor , " &
                                " CustName , " &
                                " refer , " &
                                " ref_dt , " &
                                " desc1 ," &
                                " cvalue , " &
                                " gst_type , " &
                                " gst_Rate , " &
                                " gst_amt , " &
                                " chq_no , " &
                                " cost_yn , " &
                                " doctype," &
                                " sourcesqlid ," &
                                " source," &
                                " ENTRYSTAFF   , " &
                                " ENTRYDATE   , " &
                                " LASTADDEDITSTAFF  , " &
                                " LASTADDEDITDATE   "

                vRsStr = vRsStr & ")VALUES('" & cls00Regional.String_Filter(GetDsValue(dsTemp1, "stock_id")) & "" & "'," &  'stock_id
                                  "'" & cls00Regional.String_Filter(strSysPrefix) & "'," & ' entry_no
                                  "CONVERT(smalldatetime, '" & GetDsValue(pDsDetail, "EntryDate", i) & "', 103)," & 'entry_dt
                                  " '" & GetDsValue(pDsDetail, "ItemCode", i) & "'," & ' costtype
                                  " '" & GetDsValue(pDsDetail, "CustCode", i) & "'," & ' vendor
                                  " '" & GetDsValue(pDsDetail, "CustName", i) & "'," & ' CustName   
                                  " '" & GetDsValue(pDsHeader, "VoucherNumber") & "'," & ' chq_no
                                  "GetDate() ," & ' ref_dt
                                  " '" & GetDsValue(pDsDetail, "Description", i) & "'," & ' desc1
                                  " " & cvalue & "," & ' cvalue
                                  " '" & GetDsValue(pDsDetail, "Gst", i) & "'," & ' gst_type
                                  " " & GetDsValue(pDsDetail, "Gstrate", i) & "," & ' gst_Rate
                                  " " & gst_amt & "," & ' gst_amt
                                  " '" & GetDsValue(pDsHeader, "Cheque") & "'," & ' chq_no
                                  " 'Y'," & ' cost_yn
                                  " '" & vModule & "'," & ' doctype
                                  " '" & GetDsValue(pDsDetail, "Code", i) & "'," &  ' sourcesqlid
                                  " '" & GetDsValue(pDsHeader, "Source") & "'," &  ' sourcesqlid
                                  " '" & vpStaffId & "'," & ' ENTRYSTAFF
                                  " GetDate()," & ' ENTRYDATE
                                  " '" & vpStaffId & "" & "'," & ' LASTADDEDITSTAFF
                                  " GetDate() ) "  ' LASTADDEDITDATE
            End If

            If cls00Connection.UpdateDataZW(vRsStr) = False Then
                Throw New Exception("insert into transaction error !")
                Exit Sub
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub VHP01_HPFLTS01_UPDATE(ByVal vFStock_ID As String, ByVal vTYPEPR As String, ByVal vJournal_No As String, ByVal vJOURNAL_DT As Date,
                                     ByVal vPeriod As String, ByVal vAmount As Double, ByVal vGSTAmount As Double, ByVal vCHQ_NO As String, ByVal vCHQ_DT As Date,
                                     ByVal vREMARK As String, ByVal vSource As String, ByVal vAction As String, ByVal vDocType As String, ByVal vENTRY_DT As Date,
                                     ByVal vSubCode As String, ByVal vItemCode As String, ByVal vSubClass As String, ByVal vContID As String, ByVal vContName As String,
                                     ByVal vExt As String, ByVal RedemID As String, Optional vDateFrom As String = "", Optional vDateTo As String = "")
        Try
            Dim vRsStr As String
            Dim CreditBase As Double = 0, DebitBase As Double = 0
            If vAction = "R" Then
                vRsStr = "DELETE FROM HPFLTS01 WHERE JOURNAL_NO = '" & vJournal_No & "' AND SOURCE = 'ZA' "
            Else

                Select Case vDocType
                    Case "RECV", "ARIN"
                        If UCase(vSubClass) = "FLOT-DEPOSIT" Then
                            Select Case vAmount
                                Case Is > 0
                                    CreditBase = vAmount
                                    DebitBase = 0
                                Case Is < 0
                                    CreditBase = 0
                                    DebitBase = (-1) * vAmount
                            End Select
                        Else
                            Select Case vSubCode
                                Case "FLIN"
                                    CreditBase = vAmount
                                    DebitBase = 0
                                Case "FLOT"
                                    CreditBase = vAmount
                                    DebitBase = 0
                            End Select
                        End If
                    Case "PAYV"
                        If UCase(vSubClass) = "FLOT-DEPOSIT" Then
                            Select Case vAmount
                                Case Is > 0
                                    CreditBase = 0
                                    DebitBase = vAmount
                                Case Is < 0
                                    CreditBase = (-1) * vAmount
                                    DebitBase = 0
                            End Select
                        Else
                            Select Case vSubCode
                                Case "FLIN"
                                    CreditBase = 0
                                    DebitBase = vAmount
                                Case "FLOT"
                                    CreditBase = 0
                                    DebitBase = vAmount
                            End Select
                        End If

                    Case "APIN"
                        If UCase(vSubClass) = "FLOT-DEPOSIT" Then
                            Select Case vAmount
                                Case Is > 0
                                    CreditBase = 0
                                    DebitBase = vAmount
                                Case Is < 0
                                    CreditBase = (-1) * vAmount
                                    DebitBase = 0
                            End Select
                        Else
                            Select Case vSubCode
                                Case "FLIN"
                                    CreditBase = 0
                                    DebitBase = vAmount
                                Case "FLOT"
                                    CreditBase = 0
                                    DebitBase = vAmount
                            End Select
                        End If
                End Select

                vRsStr = "INSERT INTO HPFLTS01 " &
                           "(FSTOCK_ID, " &
                            "TYPEPR, " &
                            "JOURNAL_NO, " &
                            "JOURNAL_DT, " &
                            "Period, " &
                            "CreditBase, " &
                            "DebitBase, " &
                            "GSTBase, " &
                            "CHQ_NO, " &
                            "CHQ_DT, " &
                            "REMARK, " &
                            "Source, " &
                            "DocType, " &
                            "ENTRY_NO, " &
                            "ENTRY_DT, " &
                            "SUBCODE, " &
                            "SUBCLASS," &
                            "COSTTYPE," &
                            "ContID," &
                            "ContName ," &
                            " RedemptionID," &
                            " EntryStaff," &
                            " EntryDate," &
                            " LastAddEditStaff," &
                            " LastAddEditDate "
                If (vDocType = "RECV" Or vDocType = "PAYV") And vSubCode = "FLIN" Then '[jiancheng] 20130318 ST201303-000115
                    vRsStr = vRsStr & ",Ext"
                    '[/CHRISTIAN] 20130406 ST201304-000053
                    If IsDate(vDateFrom) = True Then vRsStr = vRsStr & ",DateFrom"
                    If IsDate(vDateTo) = True Then vRsStr = vRsStr & ",DateTo"
                    '[CHRISTIAN/] 20130406 ST201304-000053
                End If
                vRsStr = vRsStr & ")VALUES('" & cls00Regional.String_Filter(vFStock_ID) & "" & "'," &
                                  " '" & cls00Regional.String_Filter(vTYPEPR) & "" & "'," &
                                  " '" & cls00Regional.String_Filter(vJournal_No) & "" & "'," &
                                  "CONVERT(smalldatetime, '" & vJOURNAL_DT & "', 103)," &
                                  "'" & vPeriod & "'," &
                                  " " & CreditBase & "," & DebitBase & "," & vGSTAmount & "," &
                                  " '" & cls00Regional.String_Filter(Left(vCHQ_NO, 20)) & "" & "'," &
                                  "CONVERT(smalldatetime, '" & vCHQ_DT & "', 103)," &
                                  " '" & cls00Regional.String_Filter(Left(vREMARK, 500)) & "'," &
                                  " '" & cls00Regional.String_Filter(vSource) & "" & "'," &
                                  " '" & cls00Regional.String_Filter(vDocType) & "" & "'," &
                                  " '" & cls05ZWheels.zDocControl_Add_ZSOFT("ZS" & Format(Now, "yy")) & "'," &
                                  "CONVERT(smalldatetime, '" & vENTRY_DT & "', 103)," &
                                  " '" & cls00Regional.String_Filter(vSubCode) & "" & "'," &
                                  "'" & cls00Regional.String_Filter(vSubClass) & "','" &
                                  cls00Regional.String_Filter(vItemCode) & "','" &
                                  cls00Regional.String_Filter(vContID) & "','" &
                                  cls00Regional.String_Filter(vContName) & "','" &
                                  cls00Regional.String_Filter(RedemID) & "','" &
                                  cls00Regional.String_Filter(vpStaffId) & "'," &
                                  "GETDATE(),'" &
                                  cls00Regional.String_Filter(vpStaffId) & "'," &
                                  "GETDATE() "
                If (vDocType = "RECV" Or vDocType = "PAYV") And vSubCode = "FLIN" Then '[jiancheng] 20130318 ST201303-000115
                    vRsStr = vRsStr & ",'" & cls00Regional.String_Filter(vExt) & "'"
                    '[/JIANCHENG] 20130405 ST201304-043
                    If IsDate(vDateFrom) = True Then vRsStr = vRsStr & ",CONVERT(DATETIME,'" & vDateFrom & "',103)"
                    If IsDate(vDateTo) = True Then vRsStr = vRsStr & ",CONVERT(DATETIME,'" & vDateTo & "',103)"
                End If
                '[/CHRISTIAN] 20130330 ST201303-000186
                'If IsDate(vDateFrom) = True Then vRsStr = vRsStr & ",CONVERT(DATETIME,'" & vDateFrom & "',103)" Else vRsStr = vRsStr & ",NULL"
                'If IsDate(vDateTo) = True Then vRsStr = vRsStr & ",CONVERT(DATETIME,'" & vDateTo & "',103)" Else vRsStr = vRsStr & ",NULL"
                '[CHRISTIAN/] 20130330 ST201303-000186
                '[JIANCHENG/] 20130405 ST201304-043
                vRsStr = vRsStr & ")" '[jiancheng] 20130318 ST201303-000115
            End If

            If cls00Connection.UpdateDataZW(vRsStr) = False Then
                Throw New Exception("insert into transaction error !")
                Exit Sub
            End If

            Call FLIN_EXT(vFStock_ID) '[CHRISTIAN] 20130402 ST201304-000020
            If RedemID = "" Then
                Dim AutoGenTrans = cls00Connection.getDataSetZW88("select * from HPCTYP88 where [type]='" & cls00Regional.String_Filter(vItemCode) & "' 
                    and SUBCODE='" & cls00Regional.String_Filter(vSubCode) & "' and SubClass='" & cls00Regional.String_Filter(vSubClass) & "'")
                Dim AutoGenTrans_insert = cls00Connection.getDataSetZW88("select * from HPCTYP88 where [type]='" & GetDsValue(AutoGenTrans, "RefCostType") & "' 
                    and SUBCODE='" & cls00Regional.String_Filter(vSubCode) & "' ")
                Dim y = GetDsValue(AutoGenTrans, "AutoGenTrans")
                If GetDsValue(AutoGenTrans, "AutoGenTrans") = "Y" And vAction <> "R" Then
                    Dim sqlStr = "INSERT INTO hpflts01 " &
                                 "(FSTOCK_ID, ENTRY_NO, ENTRY_DT, TYPEPR, JOURNAL_NO, JOURNAL_DT, AMOUNT, CHQ_NO, CHQ_DT, " &
                                 "REMARK, SOURCE, DOCTYPE, SUBCODE, SUBCLASS, COSTTYPE, DebitBase, CreditBase, EntryStaff, EntryDate, LastAddEditStaff, " &
                                 "LastAddEditDate, ContID, ContName, Period, RedemptionID) VALUES ( '" _
                                 & cls00Regional.String_Filter(vFStock_ID) & "','" & cls05ZWheels.zDocControl_Add_ZSOFT("ZS" & Format(Today, "yy")) & "', 
                                 CONVERT(DATETIME,'" & Today & "',103),'" & cls00Regional.String_Filter(vTYPEPR) & "', '" & cls00Regional.String_Filter(vJournal_No) &
                                 "', CONVERT(DATETIME,'" & Today & "',103), 0,'',NULL, '" & GetDsValue(AutoGenTrans, "RefCostType") & "', '" &
                                 cls00Regional.String_Filter(vSource) & "','" & vDocType & "', '" & vSubCode & "','" &
                                 GetDsValue(AutoGenTrans_insert, "SUBCLASS") & "','" & GetDsValue(AutoGenTrans, "RefCostType") & "','" &
                                 CreditBase & "', '" & DebitBase & "', '" & vpStaffId & "', " & Today & ", '" & vpStaffId & "', " & Today & ", '', '', " & vPeriod & ",null) "
                    cls00Connection.UpdateDataZW(sqlStr)
                End If
                AutoGenTrans_insert.Clear()
                AutoGenTrans_insert.Dispose()
                AutoGenTrans.Clear()
                AutoGenTrans.Dispose()
            End If

        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    'finish
    Public Sub HPFLOT01_UPDATE(ByVal vAction As String, ByVal pDsHeader As DataSet, ByVal pDsDetail As DataSet, ByVal i As Integer, ByVal vModule As String)
        Dim pTableName As String = "", pID As String = ""
        If GetDsValue(pDsDetail, "SUBCODE", i) = "FLIN" Then
            pTableName = "HPFLIN01"
            pID = "FLIN"
        Else
            pTableName = "HPFLOT01"
            pID = "FLOT"
        End If
        pID = pID & "ID"

        If GetDsValue(pDsDetail, "SUBCODE", i) = "FLOT" And GetDsValue(pDsDetail, "ItemSubCode", i) = "FLOT-DEPOSIT" Then
            Select Case vAction
                Case "U"
                    If vModule = "PAYV" Or vModule = "APIN" Then
                        Select Case Val(GetDsValue(pDsDetail, "ValueBase", i))
                            Case Is > 0
                                cls00Connection.UpdateDataZW("UPDATE " & pTableName & "  SET DEPOSITPAID= " & Val(GetDsValue(pDsDetail, "ValueBase", i)) & "  WHERE " & pID & " = '" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", i)) & "' ")
                            Case Is < 0
                                cls00Connection.UpdateDataZW("UPDATE " & pTableName & "  SET DEPOSITRECV= " & (-1) * Val(GetDsValue(pDsDetail, "ValueBase", i)) & "  WHERE " & pID & " = '" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", i)) & "' ")
                        End Select
                    ElseIf vModule = "RECV" Or vModule = "ARIN" Then
                        Select Case Val(GetDsValue(pDsDetail, "ValueBase", i))
                            Case Is > 0
                                cls00Connection.UpdateDataZW("UPDATE " & pTableName & " SET DEPOSITRECV= " & Val(GetDsValue(pDsDetail, "ValueBase", i)) & "  WHERE " & pID & " = '" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", i)) & "' ")
                            Case Is < 0
                                cls00Connection.UpdateDataZW("UPDATE " & pTableName & "  SET DEPOSITPAID= " & (-1) * Val(GetDsValue(pDsDetail, "ValueBase", i)) & "  WHERE " & pID & "  = '" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", i)) & "' ")
                        End Select
                    End If
                Case "R"
                    If vModule = "PAYV" Or vModule = "APIN" Then
                        cls00Connection.UpdateDataZW("UPDATE " & pTableName & "  SET DEPOSITPAID= 0  WHERE " & pID & " = '" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", i)) & "' ")
                        cls00Connection.UpdateDataZW("UPDATE " & pTableName & "  SET DEPOSITRECV= 0  WHERE " & pID & " = '" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", i)) & "' ")
                    ElseIf vModule = "RECV" Or vModule = "ARIN" Then
                        cls00Connection.UpdateDataZW("UPDATE " & pTableName & "  SET DEPOSITPAID= 0  WHERE " & pID & " = '" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", i)) & "' ")
                        cls00Connection.UpdateDataZW("UPDATE " & pTableName & "  SET DEPOSITRECV= 0  WHERE " & pID & " = '" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", i)) & "' ")
                    End If
            End Select
        Else
        End If
    End Sub
    'finish
    Public Function VHP01_FLINHPFLST01_REGNO_REV(ByVal vFLINID As String) As String
        VHP01_FLINHPFLST01_REGNO_REV = ""
        Dim ds As New DataSet
        ds = cls00Connection.getDataSetZW("SELECT SECREF,REV FROM HPFLIN01 WHERE FLINID = '" & cls00Regional.String_Filter(vFLINID) & "' ") '[jiancheng] 20130412 ST201304-097
        If RowCount(ds) <= 0 Then
            VHP01_FLINHPFLST01_REGNO_REV = ""
        Else
            VHP01_FLINHPFLST01_REGNO_REV = GetDsValue(ds, "SECREF") & " - " & GetDsValue(ds, "REV") '[jiancheng] 20130412 ST201304-097
        End If
        ds.Clear()
        ds.Dispose()
    End Function

    Public Function VHP01_FLOT_REGNO(ByVal vFLOTID As String) As String '[CHRISTIAN] 20140618 ST201406-000217
        VHP01_FLOT_REGNO = ""
        Try
            Dim ds As New DataSet
            ds = cls00Connection.getDataSetZW("SELECT SECREF FROM HPFLOT01 WHERE FLOTID = '" & cls00Regional.String_Filter(vFLOTID) & "' ")
            If RowCount(ds) <= 0 Then
                VHP01_FLOT_REGNO = ""
            Else
                VHP01_FLOT_REGNO = GetDsValue(ds, "SECREF")
            End If
            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            MsgBox("<z05FT.VHP01_FLOT_REGNO> " & ex.Message)
        End Try
    End Function

    Public Function VHP01_FLIN_REGNO(ByVal vFLOTID As String) As String '[CHRISTIAN] 20140618 ST201406-000217
        VHP01_FLIN_REGNO = ""
        Try
            Dim ds As New DataSet
            ds = cls00Connection.getDataSetZW("SELECT SECREF FROM HPFLIN01 WHERE FLINID = '" & cls00Regional.String_Filter(vFLOTID) & "' ")
            If RowCount(ds) <= 0 Then
                VHP01_FLIN_REGNO = ""
            Else
                VHP01_FLIN_REGNO = GetDsValue(ds, "SECREF")
            End If
            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            MsgBox("<z05FT.VHP01_FLIN_REGNO> " & ex.Message)
        End Try
    End Function

    Public Function VHP01_FLOT_REV(ByVal vFLOTID As String) As String '[CHRISTIAN] 20140621 ST201406-000217
        VHP01_FLOT_REV = ""
        Try
            Dim ds As New DataSet
            ds = cls00Connection.getDataSetZW("SELECT REV FROM HPFLOT01 WHERE FLOTID = '" & cls00Regional.String_Filter(vFLOTID) & "' ")
            If RowCount(ds) <= 0 Then
                VHP01_FLOT_REV = ""
            Else
                VHP01_FLOT_REV = GetDsValue(ds, "REV")
            End If
            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            MsgBox("<z05FT.VHP01_FLOT_REV> " & ex.Message)
        End Try
    End Function

    Public Function VHP01_FLIN_REV(ByVal vFLOTID As String) As String
        VHP01_FLIN_REV = ""
        Try
            Dim ds As New DataSet
            ds = cls00Connection.getDataSetZW("SELECT REV FROM HPFLIN01 WHERE FLINID = '" & cls00Regional.String_Filter(vFLOTID) & "' ")
            If RowCount(ds) <= 0 Then
                VHP01_FLIN_REV = ""
            Else
                VHP01_FLIN_REV = GetDsValue(ds, "REV")
            End If
            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            MsgBox("<z05FT.VHP01_FLIN_REV> " & ex.Message)
        End Try
    End Function
    'finish
    Public Function VHP01_HPFLST01_REGNO_REV(ByVal vFLOTID As String) As String
        VHP01_HPFLST01_REGNO_REV = ""
        Dim ds As New DataSet
        ds = cls00Connection.getDataSetZW("SELECT SECREF,REV FROM HPFLOT01 WHERE FLOTID = '" & cls00Regional.String_Filter(vFLOTID) & "' ") '[jiancheng] 20130412 ST201304-097
        If RowCount(ds) <= 0 Then
            VHP01_HPFLST01_REGNO_REV = ""
        Else
            VHP01_HPFLST01_REGNO_REV = GetDsValue(ds, "SECREF") & " - " & GetDsValue(ds, "REV") '[jiancheng] 20130412 ST201304-097
        End If
        ds.Clear()
        ds.Dispose()
    End Function


    Public Sub pRecalculateFlOT_By_SubClass(ByVal vFLOTID As String)
        pRecalculateFlOT_By_SubClass(vFLOTID, True)
    End Sub

    'finish
    Private Sub pFlotAccrualBasicTransaction(ByVal vFLOTID As String)
        Try
            vFLOTID = cls00Regional.String_Filter(vFLOTID)

            Dim Sql As String = ""

            Dim StrCondition2 As String = "   AND FSTOCK_ID='" & (vFLOTID) & "' "


            Sql = " Delete From hpflts01 Where SubCode = 'FLOT' and SUBCLASS='FLOT-LOAN-A-ISSUED' and Source = 'ZA'  " & StrCondition2
            If cls00Connection.UpdateDataZW(Sql) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

            Sql = " Delete From hpflts01 where SubCode = 'FLOT' and SUBCLASS='FLOT-LOAN-A-SETTLED' and Source = 'ZA'  " & StrCondition2
            If cls00Connection.UpdateDataZW(Sql) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")


            Dim itemCode As String = ""
            Using ds = cls00Connection.getDataSetZW88("select * from HPCTYP88 where subcode='FLOT' AND SUBCLASS='FLOT-LOAN-A-SETTLED'")
                If RowCount(ds) > 0 Then
                    itemCode = GetDsValue(ds, "TYPE")
                End If
            End Using

            Dim SqlInsert = " Insert Into " & vpSqlDatabaseZW & ".dbo.hpflts01 (
                                        FSTOCK_ID ,Entry_NO ,  ENTRY_DT , TYPEPR , JOURNAL_NO , AMOUNT , CHQ_NO , REMARK , SOURCE , DOCTYPE , SUBCODE , SUBCLASS , COSTTYPE , 
                                        DebitBase , CreditBase , EntryStaff , EntryDate , LastAddEditStaff , LastAddEditDate , GSTBase , RedemptionID , Period  ,  JOURNAL_DT   ) "




            ''Issued 
            Sql = " Select '" & vFLOTID & "' ,'FLOTAcc' , GetDate() , 'D' ,   A.VoucherNUmber , A.AppliedBase , B.Cheque  , 'Disbursement ID ' + C.DocuSubID  , 'ZA' , 'PAYV' , 'FLOT' ,
                    'FLOT-LOAN-A-ISSUED' , '" & itemCode & "' ,  A.AppliedBase ,  0  , '" & vpStaffId & "' , GetDate() ,  '" & vpStaffId & "'   , GetDate() , A.GstBase , C.DocuSubID , 
                    B.CalendarPeriod  , B.PaymentDate
                    From m02PayvDet A Inner Join m02Payv B on A.VoucherNumber = B.VoucherNumber 
				                      Inner Join m02Payable C on A.Reftype = C.VoucherNumber 
				                      Inner Join m02PayableDet D on A.Reftype = D.VoucherNumber 
                    Where B.PostStatus = 'P' and C.PostStatus = 'P' and D.ItemSubCode = 'FLOT-LOAN-ISSUED'  and C.DocuSubType = 'FLOD' and 
                          C.DocuID = '" & vFLOTID & "' "

            If cls00Connection.UpdateData(SqlInsert & Sql) = False Then Throw New Exception("RECALCULATE UPDATE Error !")


            ''Journal
            Sql = " Select '" & vFLOTID & "' ,'FLOTAcc' , GetDate() , 'D' ,  A.DebitBase , A.DebitBase , ''  , 'Disbursement ID ' + C.DocuSubID  , 'ZA' , 'JRNV' , 'FLOT' ,
                    'FLOT-LOAN-A-ISSUED' , '" & itemCode & "' ,    A.DebitBase ,  0 ,'" & vpStaffId & "' , GetDate() ,  '" & vpStaffId & "'   , GetDate() ,0  ,C.DocuSubID 
                    ,  B.CalendarPeriod    , B.JournalDate   
                    From m02JrnvDet A Inner Join m02Jrnv B on A.VoucherNumber = B.VoucherNumber 
	                                  Inner Join m02Payable C on A.Reftype = C.VoucherNumber 
				                      Inner Join m02PayableDet D on A.Reftype = D.VoucherNumber 
                    Where B.PostStatus = 'P' and C.PostStatus = 'P' and D.ItemSubCode = 'FLOT-LOAN-ISSUED' and C.DocuSubType = 'FLOD' and 
                          C.DocuID = '" & vFLOTID & "'  "

            If cls00Connection.UpdateData(SqlInsert & Sql) = False Then Throw New Exception("RECALCULATE UPDATE Error !")

            ''Payable Interest and Contra
            Sql = " Select '" & vFLOTID & "' ,'FLOTAcc' ,  GetDate() , 'D' , C.VoucherNUmber , D.AppliedBase * -1 , ''  , 'Disbursement ID ' + C.DocuSubID  , 'ZA' , 'APIN' , 'FLOT' ,
                    'FLOT-LOAN-A-ISSUED' , '" & itemCode & "' , D.AppliedBase * -1  , 0  ,  '" & vpStaffId & "' , GetDate() ,  '" & vpStaffId & "'   , GetDate() , D.GstBase * -1  ,C.DocuSubID , 
                    C.CalendarPeriod   , C.SalesDate 
                    From m02Payable C Inner Join m02PayableDet D  on C.VoucherNumber = D.VoucherNumber 
                    where C.PostStatus = 'P' and  D.ItemSubCode <> 'FLOT-LOAN-ISSUED' and  D.VoucherNumber in 
                    ( Select A.VoucherNumber From m02PayableDet A Inner Join m02Payable B on A.VoucherNumber = B.VoucherNumber 
                      Where B.PostStatus = 'P' and  A.ItemSubCode =  'FLOT-LOAN-ISSUED'  and B.DocuSubType = 'FLOD' and B.DocuID = '" & vFLOTID & "') "
            If cls00Connection.UpdateData(SqlInsert & Sql) = False Then Throw New Exception("RECALCULATE UPDATE Error !")



            ''Settled
            ''Receipt

            Sql = " Select '" & vFLOTID & "' ,'FLOTAcc' , GetDate() , 'D' ,   A.VoucherNUmber , A.AppliedBase , B.Cheque  , 'Disbursement ID ' + C.DocuSubID  , 'ZA' , 'RECV' , 'FLOT' ,
                    'FLOT-LOAN-A-SETTLED' , '" & itemCode & "' ,  0 , A.AppliedBase  , '" & vpStaffId & "' , GetDate() ,  '" & vpStaffId & "'   , GetDate() , A.GstBase , C.DocuSubID , 
                    B.CalendarPeriod    , B.ReceiptDate 
                    From m02RecvDet A Inner Join m02Recv B on A.VoucherNumber = B.VoucherNumber 
				                      Inner Join m02Sales C on A.Reftype = C.VoucherNumber 
				                      Inner Join m02SalesDet D on A.Reftype = D.VoucherNumber 
                    Where B.PostStatus = 'P' and C.PostStatus = 'P' and D.ItemSubCode = 'FLOT-LOAN-SETTLED'  and C.DocuSubType = 'FLOD' and 
                          C.DocuID = '" & vFLOTID & "' "

            If cls00Connection.UpdateData(SqlInsert & Sql) = False Then Throw New Exception("RECALCULATE UPDATE Error !")


            ''Journal
            Sql = " Select '" & vFLOTID & "' ,'FLOTAcc' , GetDate() , 'D' ,  A.CreditBase , A.CreditBase , ''  , 'Disbursement ID ' + C.DocuSubID  , 'ZA' , 'JRNV' , 'FLOT' ,
                    'FLOT-LOAN-A-SETTLED' , '" & itemCode & "' ,  0 ,  A.CreditBase ,'" & vpStaffId & "' , GetDate() ,  '" & vpStaffId & "'   , GetDate() ,0  ,C.DocuSubID 
                    ,  B.CalendarPeriod  , B.JournalDate   
                    From m02JrnvDet A Inner Join m02Jrnv B on A.VoucherNumber = B.VoucherNumber 
	                                  Inner Join m02Sales C on A.Reftype = C.VoucherNumber 
				                      Inner Join m02SalesDet D on A.Reftype = D.VoucherNumber 
                    Where B.PostStatus = 'P' and C.PostStatus = 'P' and D.ItemSubCode = 'FLOT-LOAN-SETTLED' and C.DocuSubType = 'FLOD' and 
                          C.DocuID = '" & vFLOTID & "'  "

            If cls00Connection.UpdateData(SqlInsert & Sql) = False Then Throw New Exception("RECALCULATE UPDATE Error !")




        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub pRecalculateFlOT_By_SubClass(ByVal vFLOTID As String, vUpdateSettleStatus As Boolean)
        Try
            ''Normal
            If vFLOTID = "" Then Exit Sub
            Dim Updatestr As String = ""

            Dim StrCondition As String = "   FLOTID='" & cls00Regional.String_Filter(vFLOTID) & "' "
            Dim StrCondition2 As String = "   AND FSTOCK_ID='" & cls00Regional.String_Filter(vFLOTID) & "' "

            'FLOT
            Updatestr = "UPDATE HPFLOT01 SET LOANAMTISSUED=ISNULL(( SELECT (SUM(ISNULL(DebitBase,0))-SUM(ISNULL(CreditBase,0))) AS  LOANAMTISSUED   FROM hpflts01
                                           WHERE SUBCODE='FLOT' AND SUBCLASS='FLOT-LOAN-ISSUED' " & StrCondition2 & "  )   ,0) WHERE " & StrCondition
            If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

            Updatestr = "UPDATE HPFLOT01 SET LOANAMTRECV=ISNULL(( SELECT (SUM(ISNULL(CreditBase,0))-SUM(ISNULL(DebitBase,0))) AS  LOANAMTRECV   FROM hpflts01 WHERE SUBCODE='FLOT' AND SUBCLASS='FLOT-LOAN-SETTLED' " & StrCondition2 & "  )   ,0) WHERE " & StrCondition
            If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

            Updatestr = "UPDATE HPFLOT01 SET LOANINTRECV=ISNULL(( SELECT (SUM(ISNULL(CreditBase,0))-SUM(ISNULL(DebitBase,0))) AS  LOANINTRECV   
                         FROM hpflts01 WHERE SUBCODE='FLOT' AND SUBCLASS IN ('FLOT-INT-EARNED' "

            Select Case UCase(cls00Common.pGetFiledValue("HPFLOT01", "ComputeMethod", "FLOTID", vFLOTID, vpConnStrZW))
                Case "METHOD1"

                Case "METHOD2"
                    Updatestr = Updatestr & ", 'ADDN-INT-EARNED' "
            End Select

            Updatestr = Updatestr & ") " & StrCondition2 & " ), 0) WHERE " & StrCondition
            If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

            Updatestr = "UPDATE HPFLOT01 SET OTHERINCOME=ISNULL(( SELECT (SUM(ISNULL(CreditBase,0))-SUM(ISNULL(DebitBase,0))) AS  OTHERINCOME   FROM hpflts01 WHERE SUBCODE='FLOT' AND SUBCLASS='FLOT-OTHER-INCOME' " & StrCondition2 & "  )   ,0) WHERE " & StrCondition
            If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

            Updatestr = "UPDATE HPFLOT01 SET LOANDISBOS=ISNULL(( SELECT (SUM(ISNULL(CreditBase,0))-SUM(ISNULL(DebitBase,0))) AS  LOANDISBOS   FROM hpflts01 WHERE SUBCODE='FLOT' AND SUBCLASS='FLOT-CONTRA-ITEMS' " & StrCondition2 & "  )   ,0) WHERE " & StrCondition
            If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

            Updatestr = "UPDATE HPFLOT01 SET OTHERINCOMEDUE=ISNULL(( SELECT (SUM(ISNULL(DebitBase,0))-SUM(ISNULL(CreditBase,0))) AS  OTHERINCOMEDUE   FROM hpflts01 WHERE SUBCODE='FLOT' AND SUBCLASS='FLOT-OTHER-INC-DUE' " & StrCondition2 & "  )   ,0) WHERE " & StrCondition
            If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

            Updatestr = "UPDATE HPFLOT01 SET LOANINTCHARGED=ISNULL(( SELECT (SUM(ISNULL(DebitBase,0))-SUM(ISNULL(CreditBase,0))) AS  LOANINTCHARGED   FROM hpflts01 WHERE SUBCODE='FLOT' AND SUBCLASS='FLOT-INT-CHARGED' " & StrCondition2 & "  )   ,0) WHERE " & StrCondition
            If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

            Updatestr = "UPDATE HPFLOT01 SET TopUpAmt=ISNULL(( SELECT (SUM(ISNULL(DebitBase,0))-SUM(ISNULL(CreditBase,0))) AS  TopUpAmt   FROM hpflts01 WHERE SUBCODE='FLOT' AND SUBCLASS='FLOT-CONTRA-TOP-UP' " & StrCondition2 & "  )   ,0) WHERE " & StrCondition
            If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")


            If GSAccrualBasic Then
                pFlotAccrualBasicTransaction(vFLOTID)
                ''Settle 
                Updatestr = "UPDATE HPFLOT01 Set LOANAMTACTUALISSUED=ISNULL(( Select (SUM(ISNULL(DebitBase,0))-SUM(ISNULL(CreditBase,0))) As  LOANAMTISSUED  
                                                                              FROM hpflts01 WHERE SUBCODE='FLOT' AND SUBCLASS='FLOT-LOAN-A-ISSUED' " & StrCondition2 & "  )   ,0)
                                                                              WHERE " & StrCondition
                If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")



                Updatestr = "UPDATE HPFLOT01 SET LOANAMTACTUALRECV=ISNULL(( SELECT (SUM(ISNULL(CreditBase,0))-SUM(ISNULL(DebitBase,0))) AS  LOANAMTRECV  
                                                                            FROM hpflts01 WHERE SUBCODE='FLOT' AND SUBCLASS='FLOT-LOAN-A-SETTLED' " & StrCondition2 & "  )   ,0)
                                                                            WHERE " & StrCondition
                If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")
            End If



            If vUpdateSettleStatus = True Then

                If GSAccrualBasic Then
                    'SETTLEDSTATUS
                    Updatestr = "UPDATE HPFLOT01 SET SETTLEDSTATUS='S' WHERE " & StrCondition
                    If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

                    Updatestr = "UPDATE HPFLOT01 SET SETTLEDSTATUS='O' WHERE " & StrCondition & " AND 
                                ( ISNULL(LOANAMTACTUALISSUED,0)=0   or   ISNULL (LOANAMTACTUALRECV  ,0) = 0) "
                    If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

                    Updatestr = "UPDATE HPFLOT01 SET SETTLEDSTATUS='O' WHERE " & StrCondition & " AND 
                               (  ISNULL (LOANAMTACTUALISSUED,0)   <  ISNULL (LOANAMTISSUED, 0 )  or   
                                  ISNULL (LOANAMTACTUALRECV  ,0)   <  ISNULL (LOANAMTRECV  , 0 )    ) "
                    If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")


                    Dim dsHPFLOT01 As DataSet = cls00Connection.getDataSetZW("SELECT FLOTID,SETTLEDSTATUS,SETTLEDDATE FROM HPFLOT01 WHERE " & StrCondition)
                    If GetDsValue(dsHPFLOT01, "SETTLEDSTATUS") = "S" Then
                        If GetDsValue(dsHPFLOT01, "SETTLEDDATE") = "" Then
                            Dim vTransDate As String = ""
                            Dim dsFloorTrans As DataSet = cls00Connection.getDataSetZW("SELECT TOP 1 * FROM HPFLTS01 WHERE FSTOCK_ID='" & vFLOTID & "' 
                                                                                        AND SUBCLASS='FLOT-LOAN-A-SETTLED'  ORDER BY JOURNAL_DT DESC, CODE DESC ")
                            vTransDate = GetDsValue(dsFloorTrans, "JOURNAL_DT")
                            dsFloorTrans.Clear()
                            dsFloorTrans.Dispose()

                            If vTransDate <> "" Then
                                Updatestr = "UPDATE HPFLOT01 SET SETTLEDDATE= " & cls00Regional.String_SQLDate(vTransDate) & " WHERE " & StrCondition & " "
                                If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE DATE UPDATE ERROR !")
                            End If
                        End If
                    ElseIf GetDsValue(dsHPFLOT01, "SETTLEDSTATUS") = "O" Then
                        Updatestr = "UPDATE HPFLOT01 SET SETTLEDDATE=NULL WHERE " & StrCondition & " "
                        If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE DATE UPDATE ERROR !")
                    End If
                    dsHPFLOT01.Clear()
                    dsHPFLOT01.Dispose()

                Else
                    Updatestr = "UPDATE HPFLOT01 SET SETTLEDSTATUS='S' WHERE " & StrCondition
                    If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

                    Updatestr = "UPDATE HPFLOT01 SET SETTLEDSTATUS='O' WHERE " & StrCondition & " AND ISNULL(LOANAMTISSUED,0)=0 "
                    If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

                    Updatestr = "UPDATE HPFLOT01 SET SETTLEDSTATUS='O' WHERE " & StrCondition & " AND ISNULL(LOANAMTISSUED,0)-ISNULL(LOANAMTRECV,0)<>0 "
                    If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

                    Updatestr = "UPDATE HPFLOT01 SET SETTLEDSTATUS='O' WHERE " & StrCondition & " AND ISNULL(LOANINTCHARGED,0)-ISNULL(LOANINTRECV,0)<>0 "
                    If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

                    Updatestr = "UPDATE HPFLOT01 SET SETTLEDSTATUS='O' WHERE " & StrCondition & " AND ISNULL(LOANDISBOS,0)<>0 "
                    If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

                    Dim dsHPFLOT01 As DataSet = cls00Connection.getDataSetZW("SELECT FLOTID,SETTLEDSTATUS,SETTLEDDATE FROM HPFLOT01 WHERE " & StrCondition)
                    If GetDsValue(dsHPFLOT01, "SETTLEDSTATUS") = "S" Then
                        If GetDsValue(dsHPFLOT01, "SETTLEDDATE") = "" Then
                            Dim vTransDate As String = ""
                            Dim dsFloorTrans As DataSet = cls00Connection.getDataSetZW("SELECT TOP 1 * FROM HPFLTS01 WHERE FSTOCK_ID='" & vFLOTID & "' ORDER BY JOURNAL_DT DESC, CODE DESC ")
                            vTransDate = GetDsValue(dsFloorTrans, "JOURNAL_DT")
                            dsFloorTrans.Clear()
                            dsFloorTrans.Dispose()

                            If vTransDate <> "" Then
                                Updatestr = "UPDATE HPFLOT01 SET SETTLEDDATE= " & cls00Regional.String_SQLDate(vTransDate) & " WHERE " & StrCondition & " "
                                If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE DATE UPDATE ERROR !")
                            End If
                        End If
                    ElseIf GetDsValue(dsHPFLOT01, "SETTLEDSTATUS") = "O" Then
                        Updatestr = "UPDATE HPFLOT01 SET SETTLEDDATE=NULL WHERE " & StrCondition & " "
                        If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE DATE UPDATE ERROR !")
                    End If
                    dsHPFLOT01.Clear()
                    dsHPFLOT01.Dispose()
                End If
            End If

        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    'finish

    Private Sub pFlinAccrualBasicTransaction(ByVal vFLOTID As String)
        Try
            vFLOTID = cls00Regional.String_Filter(vFLOTID)

            Dim Sql As String = ""

            Dim StrCondition2 As String = "   AND FSTOCK_ID='" & (vFLOTID) & "' "


            Sql = " Delete From hpflts01 Where SubCode = 'FLIN' and SUBCLASS='FLIN-LOAN-A-ISSUED' and Source = 'ZA'  " & StrCondition2
            If cls00Connection.UpdateDataZW(Sql) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

            Sql = " Delete From hpflts01 where SubCode = 'FLIN' and SUBCLASS='FLIN-LOAN-A-SETTLED' and Source = 'ZA'  " & StrCondition2
            If cls00Connection.UpdateDataZW(Sql) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")


            Dim itemCode As String = ""
            Using ds = cls00Connection.getDataSetZW88("select * from HPCTYP88 where subcode='FLIN' AND SUBCLASS='FLIN-LOAN-A-SETTLED'")
                If RowCount(ds) > 0 Then
                    itemCode = GetDsValue(ds, "TYPE")
                End If
            End Using

            Dim SqlInsert = " Insert Into " & vpSqlDatabaseZW & ".dbo.hpflts01 (
                                        FSTOCK_ID ,Entry_NO ,  ENTRY_DT , TYPEPR , JOURNAL_NO , AMOUNT , CHQ_NO , REMARK , SOURCE , DOCTYPE , SUBCODE , SUBCLASS , COSTTYPE , 
                                        DebitBase , CreditBase , EntryStaff , EntryDate , LastAddEditStaff , LastAddEditDate , GSTBase , RedemptionID , Period ,  JOURNAL_DT  ) "


            ''Issued 
            Sql = " Select '" & vFLOTID & "' , 'FLINAcc', GetDate() , 'D' ,   A.VoucherNUmber , A.AppliedBase , B.Cheque  , 'Disbursement ID ' + C.DocuSubID  , 'ZA' , 'RECV' , 'FLIN' ,
                    'FLIN-LOAN-A-ISSUED' , '" & itemCode & "' ,  0 , A.AppliedBase  , '" & vpStaffId & "' , GetDate() ,  '" & vpStaffId & "'   , GetDate() , A.GstBase , C.DocuSubID , 
                    B.CalendarPeriod  , B.ReceiptDate
                    From m02RecvDet A Inner Join m02Recv B on A.VoucherNumber = B.VoucherNumber 
				                      Inner Join m02Sales C on A.Reftype = C.VoucherNumber 
				                      Inner Join m02SalesDet D on A.Reftype = D.VoucherNumber 
                    Where B.PostStatus = 'P' and C.PostStatus = 'P' and D.ItemSubCode = 'FLIN-LOAN-ISSUED'  and C.DocuSubType = 'FLID' and 
                          C.DocuID = '" & vFLOTID & "' "

            If cls00Connection.UpdateData(SqlInsert & Sql) = False Then Throw New Exception("RECALCULATE UPDATE Error !")


            ''Journal
            Sql = " Select '" & vFLOTID & "' ,'FLINAcc', GetDate() , 'D' ,  A.CreditBase , A.CreditBase , ''  , 'Disbursement ID ' + C.DocuSubID  , 'ZA' , 'JRNV' , 'FLIN' ,
                    'FLIN-LOAN-A-ISSUED' , '" & itemCode & "' ,  0 ,  A.CreditBase ,'" & vpStaffId & "' , GetDate() ,  '" & vpStaffId & "'   , GetDate() ,0  ,C.DocuSubID 
                    ,  B.CalendarPeriod    , B.JournalDate
                    From m02JrnvDet A Inner Join m02Jrnv B on A.VoucherNumber = B.VoucherNumber 
	                                  Inner Join m02Sales C on A.Reftype = C.VoucherNumber 
				                      Inner Join m02SalesDet D on A.Reftype = D.VoucherNumber 
                    Where B.PostStatus = 'P' and C.PostStatus = 'P' and D.ItemSubCode = 'FLIN-LOAN-ISSUED' and C.DocuSubType = 'FLID' and 
                          C.DocuID = '" & vFLOTID & "'  "

            If cls00Connection.UpdateData(SqlInsert & Sql) = False Then Throw New Exception("RECALCULATE UPDATE Error !")


            'Sales Interest and Contra
            Sql = " Select '" & vFLOTID & "' ,'FLINAcc' ,  GetDate() , 'D' , C.VoucherNUmber , D.AppliedBase * -1 , ''  , 'Disbursement ID ' + C.DocuSubID  , 'ZA' , 'APIN' , 'FLIN' ,
                    'FLIN-LOAN-A-ISSUED' , '" & itemCode & "' ,  0  ,  D.AppliedBase * -1  ,  '" & vpStaffId & "' , GetDate() ,  '" & vpStaffId & "'   , GetDate() , D.GstBase * -1  ,C.DocuSubID , 
                    C.CalendarPeriod   ,  C.SalesDate
                    From m02Sales C Inner Join m02SalesDet D  on C.VoucherNumber = D.VoucherNumber 
                    where C.PostStatus = 'P' and  D.ItemSubCode <> 'FLIN-LOAN-ISSUED' and  D.VoucherNumber in 
                    ( Select A.VoucherNumber From m02SalesDet A Inner Join m02Sales B on A.VoucherNumber = B.VoucherNumber 
                      Where B.PostStatus = 'P' and  A.ItemSubCode =  'FLIN-LOAN-ISSUED'  and B.DocuSubType = 'FLID' and B.DocuID = '" & vFLOTID & "') "
            If cls00Connection.UpdateData(SqlInsert & Sql) = False Then Throw New Exception("RECALCULATE UPDATE Error !")




            ''Settled
            ''Receipt
            Sql = " Select '" & vFLOTID & "' ,'FLINAcc', GetDate() , 'D' ,   A.VoucherNUmber , A.AppliedBase , B.Cheque  , 'Disbursement ID ' + C.DocuSubID  , 'ZA' , 'PAYV' , 'FLIN' ,
                    'FLIN-LOAN-A-SETTLED' , '" & itemCode & "' ,  A.AppliedBase ,  0  , '" & vpStaffId & "' , GetDate() ,  '" & vpStaffId & "'   , GetDate() , A.GstBase , C.DocuSubID , 
                    B.CalendarPeriod    , B.PaymentDate
                    From m02PayvDet A Inner Join m02Payv B on A.VoucherNumber = B.VoucherNumber 
				                      Inner Join m02Payable C on A.Reftype = C.VoucherNumber 
				                      Inner Join m02PayableDet D on A.Reftype = D.VoucherNumber 
                    Where B.PostStatus = 'P' and C.PostStatus = 'P' and D.ItemSubCode = 'FLIN-LOAN-SETTLED'  and C.DocuSubType = 'FLID' and 
                          C.DocuID = '" & vFLOTID & "' "

            If cls00Connection.UpdateData(SqlInsert & Sql) = False Then Throw New Exception("RECALCULATE UPDATE Error !")


            ''Journal
            Sql = " Select '" & vFLOTID & "' ,'FLINAcc' , GetDate() , 'D' ,  A.DebitBase , A.DebitBase , ''  , 'Disbursement ID ' + C.DocuSubID  , 'ZA' , 'JRNV' , 'FLIN' ,
                    'FLIN-LOAN-A-SETTLED' , '" & itemCode & "' ,    A.DebitBase ,  0 ,'" & vpStaffId & "' , GetDate() ,  '" & vpStaffId & "'   , GetDate() ,0  ,C.DocuSubID 
                    ,  B.CalendarPeriod   ,B.JournalDate  
                    From m02JrnvDet A Inner Join m02Jrnv B on A.VoucherNumber = B.VoucherNumber 
	                                  Inner Join m02Payable C on A.Reftype = C.VoucherNumber 
				                      Inner Join m02PayableDet D on A.Reftype = D.VoucherNumber 
                    Where B.PostStatus = 'P' and C.PostStatus = 'P' and D.ItemSubCode = 'FLIN-LOAN-SETTLED' and C.DocuSubType = 'FLID' and 
                          C.DocuID = '" & vFLOTID & "'  "

            If cls00Connection.UpdateData(SqlInsert & Sql) = False Then Throw New Exception("RECALCULATE UPDATE Error !")




        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub pRecalculateFlIN_By_SubClass(ByVal vFLINID As String)
        Try
            If vFLINID = "" Then Exit Sub
            Dim StrCondition As String = "   FLINID='" & cls00Regional.String_Filter(vFLINID) & "' "
            Dim Updatestr As String = ""
            Dim StrCondition2 As String = "   AND FSTOCK_ID='" & cls00Regional.String_Filter(vFLINID) & "' "


            'FLIN
            Updatestr = "UPDATE HPFLIN01 SET LOANAMTRECEIVED=ISNULL(( SELECT (SUM(ISNULL(CreditBase,0))-SUM(ISNULL(DebitBase,0))) AS  LOANAMTRECEIVED   FROM hpflts01 WHERE SUBCODE='FLIN' AND SUBCLASS='FLIN-LOAN-ISSUED' " & StrCondition2 & "  )   ,0) WHERE " & StrCondition
            If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

            Updatestr = "UPDATE HPFLIN01 SET LOANAMTPAID=ISNULL(( SELECT (SUM(ISNULL(DebitBase,0))-SUM(ISNULL(CreditBase,0))) AS  LOANAMTPAID   FROM hpflts01 WHERE SUBCODE='FLIN' AND SUBCLASS='FLIN-LOAN-SETTLED' " & StrCondition2 & "  )   ,0) WHERE " & StrCondition
            If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

            Updatestr = "UPDATE HPFLIN01 SET LOANINTPAID=ISNULL(( SELECT (SUM(ISNULL(DebitBase,0))-SUM(ISNULL(CreditBase,0))) AS  LOANINTPAID   FROM hpflts01 WHERE SUBCODE='FLIN' AND SUBCLASS='FLIN-INT-INCURRED' " & StrCondition2 & "  )   ,0) WHERE " & StrCondition
            If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

            Updatestr = "UPDATE HPFLIN01 SET LOANINTCHARGED=ISNULL(( SELECT (SUM(ISNULL(DebitBase,0))-SUM(ISNULL(CreditBase,0)))*-1 AS  LOANINTCHARGED   FROM hpflts01 WHERE SUBCODE='FLIN' AND SUBCLASS='FLIN-INT-CHARGED' " & StrCondition2 & "  )   ,0) WHERE " & StrCondition
            If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

            Updatestr = "UPDATE HPFLIN01 SET OTHERCOST=ISNULL(( SELECT (SUM(ISNULL(DebitBase,0))-SUM(ISNULL(CreditBase,0))) AS  OTHERCOST   FROM hpflts01 WHERE SUBCODE='FLIN' AND SUBCLASS='FLIN-OTHER-COST' " & StrCondition2 & "  )   ,0) WHERE " & StrCondition
            If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

            Updatestr = "UPDATE HPFLIN01 SET LOANDISBOS=ISNULL(( SELECT (SUM(ISNULL(DebitBase,0))-SUM(ISNULL(CreditBase,0))) AS  LOANDISBOS   FROM hpflts01 WHERE SUBCODE='FLIN' AND SUBCLASS='FLIN-CONTRA-ITEMS' " & StrCondition2 & "  )   ,0) WHERE " & StrCondition
            If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")


            If GSAccrualBasic Then
                pFlinAccrualBasicTransaction(vFLINID)
                ''Settle 
                Updatestr = "UPDATE HPFLIN01 Set LoanAmtActualReceived=ISNULL(( Select (SUM(ISNULL(CreditBase,0))-SUM(ISNULL(DebitBase,0))) As  LOANAMTISSUED  
                                                                              FROM hpflts01 WHERE SUBCODE='FLIN' AND SUBCLASS='FLIN-LOAN-A-ISSUED' " & StrCondition2 & "  )   ,0)
                                                                              WHERE " & StrCondition
                If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

                Updatestr = "UPDATE HPFLIN01 SET LoanAmtActualPaid=ISNULL(( SELECT (SUM(ISNULL(DebitBase,0))-SUM(ISNULL(CreditBase,0))) AS  LOANAMTRECV  
                                                                            FROM hpflts01 WHERE SUBCODE='FLIN' AND SUBCLASS='FLIN-LOAN-A-SETTLED' " & StrCondition2 & "  )   ,0)
                                                                            WHERE " & StrCondition
                If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

                'SETTLEDSTATUS
                Updatestr = "UPDATE HPFLIN01 SET SETTLEDSTATUS='S' WHERE " & StrCondition
                If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

                Updatestr = "UPDATE HPFLIN01 SET SETTLEDSTATUS='O' WHERE " & StrCondition & " AND 
                                    (  ISNULL(LoanAmtActualReceived,0)=0 or ISNULL(LoanAmtActualPaid,0)=0 )"
                If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

                Updatestr = "UPDATE HPFLIN01 SET SETTLEDSTATUS='O' WHERE " & StrCondition & " AND 
                                   ( ISNULL(LoanAmtActualReceived,0)   <  ISNULL(LOANAMTRECEIVED,0)   or
                                     ISNULL(LoanAmtActualPaid    ,0)   <  ISNULL(LOANAMTPAID    ,0)   )  "

                If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

                Dim dsHPFLIN01 As DataSet = cls00Connection.getDataSetZW("SELECT FLINID,SETTLEDSTATUS,SETTLEDDATE,SECREF,REV FROM HPFLIN01 WHERE " & StrCondition)
                If GetDsValue(dsHPFLIN01, "SETTLEDSTATUS") = "S" Then

                    If GetDsValue(dsHPFLIN01, "SETTLEDDATE") = "" Then

                        Dim vTransDate As String = ""
                        Dim dsFloorTrans As DataSet = cls00Connection.getDataSetZW("SELECT TOP 1 * FROM HPFLTS01 WHERE FSTOCK_ID='" & vFLINID & "' AND SUBCLASS='FLIN-LOAN-A-SETTLED' 
                                                                                    ORDER BY Code DESC")
                        vTransDate = GetDsValue(dsFloorTrans, "JOURNAL_DT")

                        dsFloorTrans.Clear()
                        dsFloorTrans.Dispose()

                        If vTransDate <> "" Then
                            Updatestr = "UPDATE HPFLIN01 SET SETTLEDDATE= " & cls00Regional.String_SQLDate(vTransDate) & " WHERE " & StrCondition & " "
                            If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE DATE UPDATE ERROR !")

                            If GetDsValue(dsHPFLIN01, "SECREF") <> "" And GetDsValue(dsHPFLIN01, "REV") <> "" Then
                                Updatestr = "UPDATE HPINVT01 SET flrAct_EndDate = " & cls00Regional.String_SQLDate(vTransDate) & " WHERE REG_NO = '" & GetDsValue(dsHPFLIN01, "SECREF") & "' AND REV = '" & GetDsValue(dsHPFLIN01, "REV") & "' "
                                If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")
                            End If
                        End If
                    End If
                ElseIf GetDsValue(dsHPFLIN01, "SETTLEDSTATUS") = "O" Then

                    Updatestr = "UPDATE HPFLIN01 SET SETTLEDDATE=NULL WHERE " & StrCondition & " "
                    If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE DATE UPDATE ERROR !")

                    If GetDsValue(dsHPFLIN01, "SECREF") <> "" And GetDsValue(dsHPFLIN01, "REV") <> "" Then
                        Updatestr = "UPDATE HPINVT01 SET flrAct_EndDate=NULL WHERE REG_NO = '" & GetDsValue(dsHPFLIN01, "SECREF") & "' AND REV = '" & GetDsValue(dsHPFLIN01, "REV") & "' "
                        If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")
                    End If
                End If


            Else

                'SETTLEDSTATUS
                Updatestr = "UPDATE HPFLIN01 SET SETTLEDSTATUS='S' WHERE " & StrCondition
                If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

                Updatestr = "UPDATE HPFLIN01 SET SETTLEDSTATUS='O' WHERE " & StrCondition & " AND ISNULL(LOANAMTRECEIVED,0)=0 "
                If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

                Updatestr = "UPDATE HPFLIN01 SET SETTLEDSTATUS='O' WHERE " & StrCondition & " AND ISNULL(LOANAMTRECEIVED,0)-ISNULL(LOANAMTPAID,0)<>0 "
                If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")


                Updatestr = "UPDATE HPFLIN01 SET SETTLEDSTATUS='O' WHERE " & StrCondition & " AND ISNULL(LOANDISBOS,0)<>0 "
                If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

                Updatestr = "UPDATE HPFLIN01 SET SETTLEDSTATUS='O' WHERE " & StrCondition & " AND ISNULL(LOANINTCHARGED,0)-ISNULL(LOANINTPAID,0)>0 "
                If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")

                Dim dsHPFLIN01 As DataSet = cls00Connection.getDataSetZW("SELECT FLINID,SETTLEDSTATUS,SETTLEDDATE,SECREF,REV FROM HPFLIN01 WHERE " & StrCondition)

                If GetDsValue(dsHPFLIN01, "SETTLEDSTATUS") = "S" Then

                    If GetDsValue(dsHPFLIN01, "SETTLEDDATE") = "" Then

                        Dim vTransDate As String = ""
                        Dim dsFloorTrans As DataSet = cls00Connection.getDataSetZW("SELECT TOP 1 * FROM HPFLTS01 WHERE FSTOCK_ID='" & vFLINID & "' ORDER BY Code DESC")
                        vTransDate = GetDsValue(dsFloorTrans, "JOURNAL_DT")

                        dsFloorTrans.Clear()
                        dsFloorTrans.Dispose()

                        If vTransDate <> "" Then
                            Updatestr = "UPDATE HPFLIN01 SET SETTLEDDATE= " & cls00Regional.String_SQLDate(vTransDate) & " WHERE " & StrCondition & " "
                            If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE DATE UPDATE ERROR !")

                            If GetDsValue(dsHPFLIN01, "SECREF") <> "" And GetDsValue(dsHPFLIN01, "REV") <> "" Then
                                Updatestr = "UPDATE HPINVT01 SET flrAct_EndDate = " & cls00Regional.String_SQLDate(vTransDate) & " WHERE REG_NO = '" & GetDsValue(dsHPFLIN01, "SECREF") & "' AND REV = '" & GetDsValue(dsHPFLIN01, "REV") & "' "
                                If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")
                            End If
                        End If
                    End If
                ElseIf GetDsValue(dsHPFLIN01, "SETTLEDSTATUS") = "O" Then
                    Updatestr = "UPDATE HPFLIN01 SET SETTLEDDATE=NULL WHERE " & StrCondition & " "
                    If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE DATE UPDATE ERROR !")

                    If GetDsValue(dsHPFLIN01, "SECREF") <> "" And GetDsValue(dsHPFLIN01, "REV") <> "" Then
                        Updatestr = "UPDATE HPINVT01 SET flrAct_EndDate=NULL WHERE REG_NO = '" & GetDsValue(dsHPFLIN01, "SECREF") & "' AND REV = '" & GetDsValue(dsHPFLIN01, "REV") & "' "
                        If cls00Connection.UpdateDataZW(Updatestr) = False Then Throw New Exception("RECALCULATE UPDATE ERROR !")
                    End If
                End If
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub pRecalculateFacUtilisedAmt(ByVal pFacilityID As String)
        Dim ds As DataSet = cls00Connection.getDataSetZW("Select * from HPFacility01 where FacilityID = '" & pFacilityID & "' ")
        If RowCount(ds) <= 0 Then Exit Sub

        Dim SqlUpdate As String
        SqlUpdate = "Update HPFacility01 set UtiliseOAmt = (select SUM(ISNULL(PrincipleAmount,0) - isnull(SettledPrinciple,0)) from HPFacDrawDown01 where FacilityID = HPFacility01.facilityid AND (isnull(ST,'O') <> 'V') group by facilityid) where FacilityID = '" & pFacilityID & "' "

        If cls00Connection.UpdateDataZW(SqlUpdate) = False Then MsgBox("RECALCULATE UPDATE ERROR !")

        ds.Clear()
        ds.Dispose()
    End Sub

    Public Sub pRecalculateFlIN_By_SubClass_Drawdown(ByVal pDrawdownID As String)
        Try
            If pDrawdownID = "" Then Exit Sub
            Dim ds As DataSet = cls00Connection.getDataSetZW("Select * from HPFacDrawDown01 where DrawDownID = '" & pDrawdownID & "' ")
            If RowCount(ds) <= 0 Then Exit Sub
            If GetDsValue(ds, "ST") = "V" Then Exit Sub
            ds.Clear()
            ds.Dispose()

            Dim StrCondition As String = "   DrawDownID='" & cls00Regional.String_Filter(pDrawdownID) & "' "
            Dim Updatestr As String = ""

            'FLIN
            'Updatestr = "UPDATE HPFacDrawDown01 SET PrincipleAmount=ISNULL(( SELECT (SUM(ISNULL(DebitBase,0))-SUM(ISNULL(CreditBase,0))) AS  PrincipleAmount   FROM hpflts01 WHERE SUBCODE='FLIN' AND SUBCLASS='FLIN-LOAN-ISSUED' and " & StrCondition & "  )   ,0) WHERE " & StrCondition
            Updatestr = "UPDATE HPFacDrawDown01 SET PrincipleAmount=ISNULL(( SELECT (SUM(ISNULL(CreditBase,0))-SUM(ISNULL(DebitBase,0))) AS  PrincipleAmount   FROM hpflts01 WHERE SUBCODE='FLIN' AND SUBCLASS='FLIN-LOAN-ISSUED' and " & StrCondition & "  )   ,0) WHERE " & StrCondition
            If cls00Connection.UpdateDataZW(Updatestr) = False Then MsgBox("RECALCULATE UPDATE ERROR !")

            'Updatestr = "UPDATE HPFacDrawDown01 SET SettledPrinciple=ISNULL(( SELECT (SUM(ISNULL(CreditBase,0))-SUM(ISNULL(DebitBase,0))) AS  SettledPrinciple   FROM hpflts01 WHERE SUBCODE='FLIN' AND SUBCLASS='FLIN-LOAN-SETTLED' and " & StrCondition & "  )   ,0) WHERE " & StrCondition
            Updatestr = "UPDATE HPFacDrawDown01 SET SettledPrinciple=ISNULL(( SELECT (SUM(ISNULL(DebitBase,0))-SUM(ISNULL(CreditBase,0))) AS  SettledPrinciple   FROM hpflts01 WHERE SUBCODE='FLIN' AND SUBCLASS='FLIN-LOAN-SETTLED' and " & StrCondition & "  )   ,0) WHERE " & StrCondition
            If cls00Connection.UpdateDataZW(Updatestr) = False Then MsgBox("RECALCULATE UPDATE ERROR !")

            Updatestr = "UPDATE HPFacDrawDown01 SET OSPrinciple = isnull(PrincipleAmount,0)-isnull(SettledPrinciple,0)  WHERE " & StrCondition
            'Updatestr = "UPDATE HPFacDrawDown01 SET OSPrinciple = ISNULL(( SELECT (SUM(ISNULL(PrincipleAmount,0))-SUM(ISNULL(SettledPrinciple,0))) AS  OSPrinciple   FROM HPFacDrawDown01 WHERE " & StrCondition
            If cls00Connection.UpdateDataZW(Updatestr) = False Then MsgBox("RECALCULATE UPDATE ERROR !")



            'Updatestr = "UPDATE HPFacDrawDown01 SET LateIntCharge=ISNULL(( SELECT (SUM(ISNULL(DebitBase,0))-SUM(ISNULL(CreditBase,0))) AS  LateIntCharge   FROM hpflts01 WHERE SUBCODE='FLIN' AND SUBCLASS='FLDN-LATE-CHARGED' and " & StrCondition & "  )   ,0) WHERE " & StrCondition
            Updatestr = "UPDATE HPFacDrawDown01 SET LateIntCharge=ISNULL(( SELECT (SUM(ISNULL(CreditBase,0))-SUM(ISNULL(DebitBase,0))) AS  LateIntCharge   FROM hpflts01 WHERE SUBCODE='FLIN' AND SUBCLASS='FLDN-LATE-CHARGED' and " & StrCondition & "  )   ,0) WHERE " & StrCondition
            If cls00Connection.UpdateDataZW(Updatestr) = False Then MsgBox("RECALCULATE UPDATE ERROR !")

            'Updatestr = "UPDATE HPFacDrawDown01 SET SettledLateIntCharge=ISNULL(( SELECT (SUM(ISNULL(CreditBase,0))-SUM(ISNULL(DebitBase,0))) AS  SettledLateIntCharge   FROM hpflts01 WHERE SUBCODE='FLIN' AND SUBCLASS='FLDN-LATE-INCURRED' and " & StrCondition & "  )   ,0) WHERE " & StrCondition
            Updatestr = "UPDATE HPFacDrawDown01 SET SettledLateIntCharge=ISNULL(( SELECT (SUM(ISNULL(DebitBase,0))-SUM(ISNULL(CreditBase,0))) AS  SettledLateIntCharge   FROM hpflts01 WHERE SUBCODE='FLIN' AND SUBCLASS='FLDN-LATE-INCURRED' and " & StrCondition & "  )   ,0) WHERE " & StrCondition
            If cls00Connection.UpdateDataZW(Updatestr) = False Then MsgBox("RECALCULATE UPDATE ERROR !")

            Updatestr = "UPDATE HPFacDrawDown01 SET OSLateInt=isnull(LateIntCharge,0)-isnull(SettledLateIntCharge,0)  WHERE " & StrCondition
            If cls00Connection.UpdateDataZW(Updatestr) = False Then MsgBox("RECALCULATE UPDATE ERROR !")




            'Updatestr = "UPDATE HPFacDrawDown01 SET IntCharged=ISNULL(( SELECT (SUM(ISNULL(DebitBase,0))-SUM(ISNULL(CreditBase,0))) AS  IntCharged   FROM hpflts01 WHERE SUBCODE='FLIN' AND SUBCLASS='FLIN-INT-CHARGED' and " & StrCondition & "  )   ,0) WHERE " & StrCondition
            Updatestr = "UPDATE HPFacDrawDown01 SET IntCharged=ISNULL(( SELECT (SUM(ISNULL(CreditBase,0))-SUM(ISNULL(DebitBase,0))) AS  IntCharged   FROM hpflts01 WHERE SUBCODE='FLIN' AND SUBCLASS='FLIN-INT-CHARGED' and " & StrCondition & "  )   ,0) WHERE " & StrCondition
            If cls00Connection.UpdateDataZW(Updatestr) = False Then MsgBox("RECALCULATE UPDATE ERROR !")

            'Updatestr = "UPDATE HPFacDrawDown01 SET SettledIntCharged=ISNULL(( SELECT (SUM(ISNULL(CreditBase,0))-SUM(ISNULL(DebitBase,0))) AS  SettledIntCharged   FROM hpflts01 WHERE SUBCODE='FLIN' AND SUBCLASS='FLIN-INT-INCURRED' and " & StrCondition & "  )   ,0) WHERE " & StrCondition
            Updatestr = "UPDATE HPFacDrawDown01 SET SettledIntCharged=ISNULL(( SELECT (SUM(ISNULL(DebitBase,0))-SUM(ISNULL(CreditBase,0))) AS  SettledIntCharged   FROM hpflts01 WHERE SUBCODE='FLIN' AND SUBCLASS='FLIN-INT-INCURRED' and " & StrCondition & "  )   ,0) WHERE " & StrCondition
            If cls00Connection.UpdateDataZW(Updatestr) = False Then MsgBox("RECALCULATE UPDATE ERROR !")

            Updatestr = "UPDATE HPFacDrawDown01 SET OSInterest=isnull(IntCharged,0)-isnull(SettledIntCharged,0)  WHERE " & StrCondition
            If cls00Connection.UpdateDataZW(Updatestr) = False Then MsgBox("RECALCULATE UPDATE ERROR !")



            'Updatestr = "UPDATE HPFacDrawDown01 SET OtherCharge=ISNULL(( SELECT  SUM(ISNULL(DebitBase,0)) AS  OtherCharge   FROM hpflts01 WHERE SUBCODE='FLIN' AND SUBCLASS='FLIN-OTHER-COST' and " & StrCondition & "  )   ,0) WHERE " & StrCondition
            Updatestr = "UPDATE HPFacDrawDown01 SET OtherCharge=ISNULL(( SELECT  SUM(ISNULL(CreditBase,0)) AS  OtherCharge   FROM hpflts01 WHERE SUBCODE='FLIN' AND SUBCLASS='FLIN-OTHER-COST' and " & StrCondition & "  )   ,0) WHERE " & StrCondition
            If cls00Connection.UpdateDataZW(Updatestr) = False Then MsgBox("RECALCULATE UPDATE ERROR !")


            'Updatestr = "UPDATE HPFacDrawDown01 SET SettledOtherCharge=ISNULL(( SELECT  SUM(ISNULL(CreditBase,0)) AS  SettledOtherCharge   FROM hpflts01 WHERE SUBCODE='FLIN' AND SUBCLASS='FLIN-OTHER-COST' and " & StrCondition & "  )   ,0) WHERE " & StrCondition
            Updatestr = "UPDATE HPFacDrawDown01 SET SettledOtherCharge=ISNULL(( SELECT  SUM(ISNULL(DebitBase,0)) AS  SettledOtherCharge   FROM hpflts01 WHERE SUBCODE='FLIN' AND SUBCLASS='FLIN-OTHER-COST' and " & StrCondition & "  )   ,0) WHERE " & StrCondition
            If cls00Connection.UpdateDataZW(Updatestr) = False Then MsgBox("RECALCULATE UPDATE ERROR !")


            Updatestr = "UPDATE HPFacDrawDown01 SET OSOther=ISNULL(( SELECT (SUM(ISNULL(CreditBase,0))-SUM(ISNULL(DebitBase,0))) AS  OSOther   FROM hpflts01 WHERE SUBCODE='FLIN' AND SUBCLASS='FLIN-OTHER-COST' and " & StrCondition & "  )   ,0) WHERE " & StrCondition
            If cls00Connection.UpdateDataZW(Updatestr) = False Then MsgBox("RECALCULATE UPDATE ERROR !")


            'SETTLEDSTATUS
            Updatestr = "UPDATE HPFacDrawDown01 SET SettSt='O' WHERE " & StrCondition
            If cls00Connection.UpdateDataZW(Updatestr) = False Then MsgBox("RECALCULATE UPDATE ERROR !")

            Updatestr = "UPDATE HPFacDrawDown01 SET SettSt='S' WHERE " & StrCondition & " AND (ISNULL(OSPrinciple,0)=0  and ISNULL(OSLateInt,0)=0 and ISNULL(OSInterest,0)=0 and ISNULL(OSOther,0)=0) AND ST = 'D' "
            If cls00Connection.UpdateDataZW(Updatestr) = False Then MsgBox("RECALCULATE UPDATE ERROR !")

            Dim dsHPFLIN01 As DataSet = cls00Connection.getDataSetZW("SELECT * FROM HPFacDrawDown01 WHERE " & StrCondition)

            If GetDsValue(dsHPFLIN01, "SettSt").ToUpper = "S" Then

                If IsDate(GetDsValue(dsHPFLIN01, "SettledDate")) = False Then

                    Dim vTransDate As String = ""
                    Dim dsFloorTrans As DataSet = cls00Connection.getDataSetZW("SELECT TOP 1 * FROM HPFLTS01 WHERE " & StrCondition & " ORDER BY Code DESC")
                    If RowCount(dsFloorTrans) > 0 Then vTransDate = GetDsValue(dsFloorTrans, "JOURNAL_DT")

                    dsFloorTrans.Clear()
                    dsFloorTrans.Dispose()

                    If IsDate(vTransDate) Then

                        Updatestr = "UPDATE HPFacDrawDown01 SET SettledDate=  convert(datetime,'" & CDate(vTransDate).ToString("dd/MM/yyyy HH:mm") & "',103) WHERE " & StrCondition & " "
                        If cls00Connection.UpdateDataZW(Updatestr) = False Then MsgBox("RECALCULATE DATE UPDATE ERROR !")



                    End If
                End If
            ElseIf GetDsValue(dsHPFLIN01, "SettSt").ToUpper = "O" Then
                Updatestr = "UPDATE HPFacDrawDown01 SET SettledDate=NULL WHERE " & StrCondition & " "
                If cls00Connection.UpdateDataZW(Updatestr) = False Then MsgBox("RECALCULATE DATE UPDATE ERROR !")


            End If
        Catch ex As Exception
            MsgBox("<z05FT.pRecalculateFlIN_By_SubClass_Drawdown> " & ex.Message)
        End Try
    End Sub


    Public Sub pCheckCurrentFlOT(ByVal code As String)
        Try

            If GSAccrualBasic Then

                Dim sql As String = " Select SUM(isNULL( LoanAmtRecv , 0 )  - isNUll(LoanAmtActualRecv , 0)   ) Total From hpFlot01 A " &
                                    " inner Join " & vpSqlDatabaseZW88 & ".dbo.hpdssb88 B on A.BORROWERID = B.ContactID 
                                        where B.Code = '" & code & "' AND A.Status <> 'V'"

                Using ds1 = cls00Connection.getDataSetZW(sql)
                    If RowCount(ds1) > 0 Then
                        cls00Connection.UpdateDataZW88(" Update hpdssb88  Set FLOTLOANCURRENT = " & Format2Value(GetDsValue(ds1, "Total")) & " where Code = '" & code & "'  ")
                    End If
                End Using

                sql = " Select SUM(isNULL( BalanceBase , 0 ) ) Total From  " & vpSqlDatabase & ".dbo.m02Sales Where DOCUSubID  in 
                       (  select REDEM_ID From HPFLOTREDEM01 A Inner Join  hpFlot01 B on  A.FLOTID = B.FLOTID 
                                                               Inner Join " & vpSqlDatabaseZW88 & ".dbo.hpdssb88 C  on B.BORROWERID = C.ContactID  
                           where  C.Code  = '" & code & "' )  and PostStatus = 'P' "

                Using ds1 = cls00Connection.getDataSetZW(sql)
                    If RowCount(ds1) > 0 Then
                        cls00Connection.UpdateDataZW88(" Update hpdssb88  Set FLOTCREDITCURRENT = " & Format2Value(GetDsValue(ds1, "Total")) &
                                                       " where Code =  '" & code & "'  ")

                    End If
                End Using


            Else

                code = cls00Regional.String_Filter(code)

                Dim sqlUpdate As String = "
                   With FLOTISSUED as ( select isnull((SUM(ISNULL(DebitBase,0))-SUM(ISNULL(CreditBase,0))),0) total  , '" & code & "' as  bankcode
					                    from hpflts01 a left join hpflot01 b on a.fstock_id=b.flotid where SUBCODE='FLOT'
                                        AND SUBCLASS='FLOT-LOAN-ISSUED' and  b.BORROWERID= '" & code & "' and b.status='P'
					                  ) ,
                       FLOTSETTLED as ( select isnull((SUM(ISNULL(DebitBase,0))-SUM(ISNULL(CreditBase,0))),0)  total , '" & code & "' as bankCode 
				                         from hpflts01 a  left join hpflot01 b on a.fstock_id=b.flotid where SUBCODE='FLOT'
                                         AND SUBCLASS='FLOT-LOAN-SETTLED' and  b.BORROWERID= '" & code & "' and b.status='P' 
						              ) , 
                    FLOTINTCHARGED as ( select isnull((SUM(ISNULL(DebitBase,0))-SUM(ISNULL(CreditBase,0))),0)  total , '" & code & "' as bankCode 
				                        from hpflts01 a  left join hpflot01 b on a.fstock_id=b.flotid where SUBCODE='FLOT'
                                        AND SUBCLASS='FLOT-INT-CHARGED' and  b.BORROWERID= '" & code & "' and b.status='P'
						              ) , 
                     FLOTINTEARNED as ( select isnull((SUM(ISNULL(DebitBase,0))-SUM(ISNULL(CreditBase,0))),0)  total , '" & code & "' as bankCode 
				                        from hpflts01 a  left join hpflot01 b on a.fstock_id=b.flotid where SUBCODE='FLOT'
                                        AND SUBCLASS='FLOT-INT-EARNED' and  b.BORROWERID= '" & code & "' and b.status='P'
						              ) , 
                   FLOTOTHERINCDUE as ( select isnull((SUM(ISNULL(DebitBase,0))-SUM(ISNULL(CreditBase,0))),0)  total , '" & code & "' as bankCode 
				                        from hpflts01 a  left join hpflot01 b on a.fstock_id=b.flotid where SUBCODE='FLOT'
                                        AND SUBCLASS='FLOT-OTHER-INC-DUE' and  b.BORROWERID= '" & code & "' and b.status='P'
						              ) , 
                   FLOTOTHERINCOME as ( select isnull((SUM(ISNULL(DebitBase ,0))-SUM(ISNULL(CreditBase,0))),0)  total , '" & code & "' as bankCode 
				                        from hpflts01 a  left join hpflot01 b on a.fstock_id=b.flotid where SUBCODE='FLOT'
                                        AND SUBCLASS='FLOT-OTHER-INCOME' and  b.BORROWERID= '" & code & "' and b.status='P'
						              ) ,
                   FLOTCONTRAITEMS as ( select isnull((SUM(ISNULL(DebitBase,0))-SUM(ISNULL(CreditBase,0))),0)  total , '" & code & "' as bankCode 
				                        from hpflts01 a  left join hpflot01 b on a.fstock_id=b.flotid where SUBCODE='FLOT'
                                        AND SUBCLASS='FLOT-CONTRA-ITEMS' and  b.BORROWERID= '" & code & "' and b.status='P'
						              )
                  
                  Update A Set FLOTLOANCURRENT = B.LoanCurrent , FLOTCREDITCURRENT = B.CreditCurrent 
                        From 
                        " & vpSqlDatabaseZW88 & ".dbo.hpdssb88   A Inner JOin 
                        (
                        Select (A.total +  B.total + C.total +  D.total +  E.total +  F.total +  G.total )  CreditCurrent , (A.total +  B.total ) LoanCurrent , A.bankCode  From FLOTISSUED  A  
						                        Inner Join FLOTSETTLED B on A.bankCode = B.bankCode 
						                        Inner Join FLOTINTCHARGED C on A.bankCode = C.bankCode 
						                        Inner Join FLOTINTEARNED D on A.bankCode = D.bankCode 
						                        Inner Join FLOTOTHERINCOME E on A.bankCode = E.bankCode 
						                        Inner Join FLOTOTHERINCDUE F on A.bankCode = F.bankCode 
						                        Inner Join FLOTCONTRAITEMS G on A.bankCode = G.bankCode   )  B 
						                        on A.code = B.bankCode where A.code = '" & code & "'
                        "
                cls00Connection.UpdateDataZW(sqlUpdate)
            End If

        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub pCheckCurrentFlin(ByVal code As String)
        Dim strSql As String = ""

        If GSAccrualBasic Then


            Dim sql As String = " Select SUM(isNULL( LoanAmtPaid , 0 )  - isNUll(LoanAmtActualPaid , 0)   ) Total From 
                                  hpFLIN01 A Inner Join " & vpSqlDatabaseZW88 & ".dbo.hpbank88 B  on A.FinanceID = B.ContactID " &
                                " Where b.Code   =  '" & code & "' AND A.Status <> 'V'"


            Using ds1 = cls00Connection.getDataSetZW(sql)
                If RowCount(ds1) > 0 Then
                    cls00Connection.UpdateDataZW88(" Update HPBank88 Set FlinLoanCurrent = " & Format2Value(GetDsValue(ds1, "Total")) & "
                                                     where Code = '" & code & "'  ")
                End If
            End Using

            sql = " Select SUM(isNULL( BalanceBase , 0 ) ) Total From  " & vpSqlDatabase & ".dbo.m02Payable Where DOCUSubID 
                                      in 
                                          (  select REDEM_ID From HPFLOTREDEM01 A Inner Join 
                                                                hpFLIN01 B on  A.FLOTID = B.FLINID Inner Join " &
                                                vpSqlDatabaseZW88 & ".dbo.hpbank88 C  on B.FinanceID = C.ContactID 
            where  C.Code = '" & code & "' ) and PostStatus = 'P' "
            Using ds1 = cls00Connection.getDataSetZW(sql)
                If RowCount(ds1) > 0 Then

                    cls00Connection.UpdateDataZW88(" Update HPBank88  Set FlinCreditCurrent = " & Format2Value(GetDsValue(ds1, "Total")) &
                                                       " where Code =  '" & code & "'  ")

        End If
            End Using





        Else



            strSql = "SELECT A.SubClass, SUM(ISNULL(A.CreditBase, 0)) As C, SUM(ISNULL(DebitBase, 0)) D FROM HPFLTS01 A
                  INNER JOIN HPFLIN01 B ON A.FStock_ID=B.FLINID
                  INNER JOIN [" & vpSqlDatabaseZW88 & "].dbo.HPBank88 C ON (B.FINANCEID=IsNull(C.ContactID, '') AND IsNull(C.ContactID, '')<>'') OR (B.FINANCEID=IsNull(C.ContID, '') AND IsNull(C.ContID, '')<>'') OR (B.FINANCEID=IsNull(C.CODE, '') AND IsNull(C.CODE, '')<>'')
                  WHERE A.SubCode='FLIN' And B.Status='P' And C.Code='" & cls00Regional.String_Filter(code) & "'
                  And A.SubClass IN ('FLIN-LOAN-ISSUED', 'FLIN-LOAN-SETTLED', 'FLIN-INT-INCURRED', 'FLIN-INT-CHARGED', 'FLIN-OTHER-COST', 'FLIN-CONTRA-ITEMS')
                  GROUP BY A.SubClass"

            Dim loanAmtReceived As Decimal = 0
            Dim loanAmtPaid As Decimal = 0
            Dim loanIntPaid As Decimal = 0
            Dim loanIntCharged As Decimal = 0
            Dim otherCost As Decimal = 0
            Dim loanDisbos As Decimal = 0

            Using dsTmp As DataSet = cls00Connection.getDataSetZW(strSql)
                For i = 0 To RowCount(dsTmp) - 1
                    Select Case GetDsValue(dsTmp, "SubClass", i)
                        Case "FLIN-LOAN-ISSUED"
                            loanAmtReceived = Val(GetDsValue(dsTmp, "C", i)) - Val(GetDsValue(dsTmp, "D", i))
                        Case "FLIN-LOAN-SETTLED"
                            loanAmtPaid = Val(GetDsValue(dsTmp, "D", i)) - Val(GetDsValue(dsTmp, "C", i))
                        Case "FLIN-INT-INCURRED"
                            loanIntPaid = Val(GetDsValue(dsTmp, "D", i)) - Val(GetDsValue(dsTmp, "C", i))
                        Case "FLIN-INT-CHARGED"
                            loanIntCharged = Val(GetDsValue(dsTmp, "C", i)) - Val(GetDsValue(dsTmp, "D", i))
                        Case "FLIN-OTHER-COST"
                            otherCost = Val(GetDsValue(dsTmp, "C", i)) - Val(GetDsValue(dsTmp, "D", i))
                        Case "FLIN-CONTRA-ITEMS"
                            loanDisbos = Val(GetDsValue(dsTmp, "C", i)) - Val(GetDsValue(dsTmp, "D", i))
                    End Select
                Next
            End Using

            Dim loanCurrent As Decimal = loanAmtReceived - loanAmtPaid
            Dim creditCurrent As Decimal = loanCurrent + loanIntCharged - loanIntPaid + otherCost + loanDisbos
            cls00Connection.UpdateDataZW88("UPDATE HPBank88 SET FlinLoanCurrent=" & loanCurrent & ", FlinCreditCurrent=" & creditCurrent & " WHERE CODE='" & cls00Regional.String_Filter(code) & "'")
        End If
    End Sub

    Public Function DealerIC_Exist(ByVal vDealer As String) As Boolean
        Dim vpDs03DSSBSel As New DataSet

        DealerIC_Exist = False
        Try

            vpDs03DSSBSel = cls00Connection.getDataSetZW88("SELECT * FROM HPDSSB88 WHERE NRIC = '" & cls00Regional.String_Filter(vDealer) & "'", vpConnStrZW88)

            If vpDs03DSSBSel.Tables(0).Rows.Count <= 0 Then
                'vpSearchItem1 = ""
                DealerIC_Exist = False
            Else
                'vpSearchItem1 = vpDs03DSSBSel.Tables(0).Rows(0)!Name.ToString
                DealerIC_Exist = True
            End If

            vpDs03DSSBSel.Clear()
            vpDs03DSSBSel.Dispose()
        Catch ex As Exception
            MsgBox("<z03Person.DealerIC_Exist> " & ex.Message)
        End Try
    End Function

    Public Sub FLIN_EXT(ByVal FSTOCK_ID As String)
        Try
            '[/jiancheng] 20130318 ST201303-000115 
            '[/CHRISTIAN] 20130402 ST201303-000020
            'Call cls00Connection.UpdateDataZW("UPDATE HPFLIN01 SET Ext = (SELECT MAX(Ext) FROM HPFLTS01 WHERE FSTOCK_ID = '" & cls00Regional.String_Filter(FSTOCK_ID) & "') WHERE FLINID = '" & cls00Regional.String_Filter(FSTOCK_ID) & "' ") '[ANDREW] 20130317 ST201303-115
            'Call cls00Connection.UpdateDataZW("UPDATE HPFLIN01 SET EXTDate = (SELECT MAX(journal_dt) FROM HPFLTS01 WHERE FSTOCK_ID = '" & cls00Regional.String_Filter(FSTOCK_ID) & "') WHERE FLINID = '" & cls00Regional.String_Filter(FSTOCK_ID) & "' ") '[CHENGWENKAI]ST201303-118 1651 18032013
            Dim dsTempFLTS As DataSet = cls00Connection.getDataSetZW("SELECT TOP 1 * FROM HPFLTS01 WHERE FSTOCK_ID = '" & cls00Regional.String_Filter(FSTOCK_ID) & "' ORDER BY Ext DESC, Code DESC ")
            '[/CHRISTIAN] 20130406 ST201304-000053
            Dim dsTempFLIN As DataSet = cls00Connection.getDataSetZW("SELECT * FROM HPFLIN01 WHERE FLINID='" & FSTOCK_ID & "' ")
            Dim strSql As String

            If Val(GetDsValue(dsTempFLTS, "Ext")) > Val(GetDsValue(dsTempFLIN, "Ext")) Then
                strSql = "UPDATE HPFLIN01 SET Ext='" & GetDsValue(dsTempFLTS, "Ext") & "' "
                'strSql = "UPDATE HPFLIN01 SET Ext=" & GetDsValue(dsTemp, "Ext")
                If IsDate(GetDsValue(dsTempFLTS, "DateFrom")) Then strSql = strSql & ", EXTDate=" & cls00Regional.String_SQLDate(GetDsValue(dsTempFLTS, "DateFrom"))
                If IsDate(GetDsValue(dsTempFLTS, "DateTo")) Then strSql = strSql & ", ExtDateEnd=" & cls00Regional.String_SQLDate(GetDsValue(dsTempFLTS, "DateTo"))
                strSql = strSql & " WHERE FLINID = '" & cls00Regional.String_Filter(FSTOCK_ID) & "' "

                Call cls00Connection.UpdateDataZW(strSql)

                'Call cls00Connection.UpdateDataZW("UPDATE HPFLIN01 SET Ext=" & GetDsValue(dsTemp, "Ext") & ", EXTDate=" & cls00Regional.String_SQLDate(GetDsValue(dsTemp, "DateFrom")) & ", ExtDateEnd=" & cls00Regional.String_SQLDate(GetDsValue(dsTemp, "DateTo")) & " WHERE FLINID = '" & cls00Regional.String_Filter(FSTOCK_ID) & "' ")
            End If

            '[CHRISTIAN/] 20130406 ST201304-000053
            dsTempFLIN.Dispose()
            dsTempFLTS.Dispose()
            '[CHRISTIAN/] 20130402 ST201303-000020
            '[jiancheng/] 20130318 ST201303-000115 
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub UpdateFloorStockInterest(ByVal FlinID As String)
        '[jiancheng] 20130409 ST201304-061
        Dim dsFlin, dsMainFlin, dsFlts As DataSet
        Dim interestAmt As Decimal = 0
        dsFlin = cls00Connection.getDataSetZW("SELECT * FROM HPFLIN01 WHERE FLINID='" & cls00Regional.String_Filter(FlinID) & "'")
        If RowCount(dsFlin) <= 0 Then Exit Sub
        dsMainFlin = cls00Connection.getDataSetZW("SELECT * FROM HPFLIN01 WHERE MAINFLINID='" & cls00Regional.String_Filter(GetDsValue(dsFlin, "MAINFLINID")) & "'")
        Dim i As Integer = 0
        For i = 0 To RowCount(dsMainFlin) - 1
            dsFlts = New DataSet
            '[Jackson] ST201312-000259 08052014
            dsFlts = cls00Connection.getDataSetZW("SELECT (SUM(isnull(debitbase,0)) -SUM(isnull(creditBase,0))) as InterestAmt FROM hpflts01 a LEFT JOIN HPFLIN01 b ON a.FSTOCK_ID=b.FLINID WHERE B.STATUS = 'P' AND B.SECREF = '" & GetDsValue(dsFlin, "SECREF") & "' AND B.REV = '" & GetDsValue(dsFlin, "REV") & "'  AND a.Subcode='FLIN' AND a.SUBCLASS='FLIN-INT-INCURRED' ")
            'dsFlts = cls00Connection.getDataSetZW("SELECT (SUM(isnull(debitbase,0)) -SUM(isnull(creditBase,0))) as InterestAmt FROM hpflts01 WHERE fstock_id='" & cls00Regional.String_Filter(GetDsValue(dsMainFlin, "FLINID", i)) & "' and subcode='FLIN' and subclass='FLIN-INT-INCURRED' ")
            '[Jackson/] ST201312-000259 08052014
            If RowCount(dsFlts) > 0 Then
                interestAmt = interestAmt + Val(GetDsValue(dsFlts, "InterestAmt"))
            End If
        Next
        interestAmt = Format2Value(interestAmt)
        cls00Connection.UpdateDataZW("update hpinvt01 set flrAct_int=" & interestAmt & " where reg_no='" & cls00Regional.String_Filter(GetDsValue(dsFlin, "SECREF")) & "' and REV ='" & cls00Regional.String_Filter(GetDsValue(dsFlin, "Rev")) & "'")

    End Sub

    Public Function pGetAmount(ByVal pFStockID As String, ByVal pAsPerDate As String, ByVal type As Integer) As Decimal
        Try
            pGetAmount = pGetAmount(pFStockID, pAsPerDate, type, "")
        Catch ex As Exception
            Throw New Exception("<z05FT.pGetAmount> " & ex.Message)
        End Try
    End Function

    Public Function pGetAmount(ByVal pFStockID As String, ByVal pAsPerDate As String, ByVal type As Integer, ByVal pExcludeRedemID As String) As Decimal
        Try
            pGetAmount = 0

            If pFStockID = "" Then Exit Function
            Dim StrCondition As String = "   FLOTID='" & cls00Regional.String_Filter(pFStockID) & "' "
            Dim Updatestr As String = "", DS As New DataSet
            Dim StrCondition2 As String = "   AND FSTOCK_ID='" & cls00Regional.String_Filter(pFStockID) & "' "

            Select Case type
                Case 1
                    Updatestr = "SELECT (SUM(ISNULL(DebitBase,0))-SUM(ISNULL(CreditBase,0))) AS  LOANAMTISSUED   FROM hpflts01 WHERE SUBCODE='FLOT' AND SUBCLASS='FLOT-LOAN-ISSUED' AND JOURNAL_DT<=CONVERT(DATETIME,'" & CDate(pAsPerDate) & " 23:59:59',103) " & StrCondition2 & " "
                    DS = cls00Connection.getDataSetZW(Updatestr)
                    pGetAmount = Val(GetDsValue(DS, "LOANAMTISSUED"))
                Case 2
                    Updatestr = "SELECT (SUM(ISNULL(DebitBase,0))-SUM(ISNULL(CreditBase,0))) AS  LOANINTRECV   FROM hpflts01 WHERE SUBCODE='FLOT' AND SUBCLASS='FLOT-LOAN-SETTLED' AND JOURNAL_DT<=CONVERT(DATETIME,'" & CDate(pAsPerDate) & " 23:59:59',103) " & StrCondition2 & " "
                    DS = cls00Connection.getDataSetZW(Updatestr)
                    pGetAmount = (-1) * Val(GetDsValue(DS, "LOANINTRECV"))
                Case 3
                    If pExcludeRedemID.Trim.Length > 0 Then
                        StrCondition2 = StrCondition2 & " AND RedemptionID <> '" & cls00Regional.String_Filter(pExcludeRedemID) & "' AND code < (SELECT TOP 1 code FROM hpflts01 WHERE SUBCODE='FLOT' AND SUBCLASS='FLOT-INT-CHARGED' AND RedemptionID = '" & cls00Regional.String_Filter(pExcludeRedemID) & "' ORDER BY code DESC) "
                    End If

                    Updatestr = "SELECT (SUM(ISNULL(DebitBase,0))-SUM(ISNULL(CreditBase,0))) AS  LOANINTCHARGED   FROM hpflts01 WHERE SUBCODE='FLOT' AND SUBCLASS='FLOT-INT-CHARGED' AND JOURNAL_DT<=CONVERT(DATETIME,'" & CDate(pAsPerDate) & " 23:59:59',103) " & StrCondition2 & " "
                    DS = cls00Connection.getDataSetZW(Updatestr)
                    pGetAmount = Val(GetDsValue(DS, "LOANINTCHARGED"))
                Case 4
                    Updatestr = "SELECT (SUM(ISNULL(DebitBase,0))-SUM(ISNULL(CreditBase,0))) AS  LOANINTRECV   FROM hpflts01 WHERE SUBCODE='FLOT' AND SUBCLASS='FLOT-INT-EARNED' AND JOURNAL_DT<=CONVERT(DATETIME,'" & CDate(pAsPerDate) & " 23:59:59',103) " & StrCondition2 & " "
                    DS = cls00Connection.getDataSetZW(Updatestr)
                    pGetAmount = Val(GetDsValue(DS, "LOANINTRECV"))
            End Select
        Catch ex As Exception
            Throw New Exception("<z05FT.pGetAmount> " & ex.Message)
        End Try
    End Function

    Friend Function pGetIncludeToVEST(ByVal pType As String, ByVal pSubCode As String, ByVal pSubClass As String) As Boolean
        pGetIncludeToVEST = False
        Try
            If Not pSubCode.ToUpper.Equals("FLIN") OrElse Not pSubClass.ToUpper.Equals("FLIN-OTHER-COST") Then Exit Function

            Using ds As DataSet = cls00Connection.getDataSetZW88("SELECT IncludeToVEST FROM HPCTYP88 " _
                                                                 & " WHERE TYPE = '" & cls00Regional.String_Filter(pType) & "' AND SUBCODE = '" & cls00Regional.String_Filter(pSubCode) & "' " _
                                                                 & " AND SubClass = '" & cls00Regional.String_Filter(pSubClass) & "';")
                If RowCount(ds) > 0 Then
                    pGetIncludeToVEST = DBNull2False(ds.Tables(0).Rows(0)!IncludeToVEST)
                End If
            End Using
        Catch ex As Exception
            Throw New Exception("<z05FT.pGetIncludeToVEST> " & ex.Message)
        End Try
    End Function



End Class
