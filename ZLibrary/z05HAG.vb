Imports System.Data.SqlClient
Public Class z05HAG
    'finish
    Public Sub VHP01_HPAGTran01_UPDATE(ByVal vHP_AC As String, ByVal vTYPEPR As String, ByVal vJournal_No As String, ByVal vJOURNAL_DT As Date, ByVal vAmount As Double, ByVal vGSTAmount As Double, ByVal vCHQ_NO As String, ByVal vCHQ_DT As Date, ByVal vREMARK As String, ByVal vSource As String, ByVal vAction As String, ByVal vDocType As String, ByVal vENTRY_DT As Date, ByVal vSubCode As String, ByVal vItemCode As String, ByVal vSubClass As String, ByVal vContID As String, ByVal vContName As String, Optional ByVal vCheqRtrnSourceID As String = "")
        Dim vRsStr As String
        If vAction = "R" Then
            vRsStr = "DELETE FROM HPAGTran01 WHERE JOURNAL_NO = '" & vJournal_No & "' AND SOURCE = '" & vSource & "' "
        Else
            Dim CreditBase As Double = 0, DebitBase As Double = 0
            Select Case vTYPEPR
                Case "R"
                    If vCheqRtrnSourceID <> "" Then
                        If vAmount > 0 Then
                            CreditBase = vAmount * -1
                            DebitBase = 0
                        Else
                            CreditBase = 0
                            DebitBase = vAmount
                        End If
                    Else
                        If vAmount > 0 Then
                            CreditBase = 0
                            DebitBase = vAmount
                        Else
                            CreditBase = vAmount * -1
                            DebitBase = 0
                        End If
                    End If
                Case "P"
                    If vCheqRtrnSourceID <> "" Then
                        If vAmount > 0 Then
                            CreditBase = 0
                            DebitBase = vAmount * -1
                        Else
                            CreditBase = vAmount
                            DebitBase = 0
                        End If
                    Else
                        If vAmount > 0 Then
                            CreditBase = vAmount
                            DebitBase = 0
                        Else
                            CreditBase = 0
                            DebitBase = vAmount * -1
                        End If

                    End If
            End Select

            vRsStr = "INSERT INTO HPAGTran01 " & _
                       "(HP_AC, " & _
                        "TYPE_PR, " & _
                        "JOURNAL_NO, " & _
                        "JOURNAL_DT, " & _
                        "CREDIT_BASE, " & _
                        "DEBIT_BASE, " & _
                        "GST_BASE, " & _
                        "CHQ_No, " & _
                        "CHQ_Dt, " & _
                        "Remark, " & _
                        "SOURCE, " & _
                        "DOC_TYPE, " & _
                        "ENTRY_NO, " & _
                        "ENTRY_DT, " & _
                        "SUB_CODE, " & _
                        "SUB_CLASS,COST_TYPE,CONTACT_ID,CONTACT_NAME) VALUES "

            vRsStr = vRsStr & "('" & cls00Regional.String_Filter(vHP_AC) & "" & "'," & _
                              " '" & cls00Regional.String_Filter(vTYPEPR) & "" & "'," & _
                              " '" & cls00Regional.String_Filter(vJournal_No) & "" & "'," & _
                              "CONVERT(smalldatetime, '" & vJOURNAL_DT & "', 103)," & _
                              " " & CreditBase & "," & DebitBase & "," & vGSTAmount & "," & _
                              " '" & cls00Regional.String_Filter(Left(vCHQ_NO, 20)) & "" & "'," & _
                              "CONVERT(smalldatetime, '" & vCHQ_DT & "', 103)," & _
                              " '" & cls00Regional.String_Filter(Left(vREMARK, 500)) & "'," & _
                              " '" & cls00Regional.String_Filter(vSource) & "" & "'," & _
                              " '" & cls00Regional.String_Filter(vDocType) & "" & "'," & _
                              " '" & cls05ZWheels.zDocControl_Add_ZSOFT("AG" & Format(Now, "yy")) & "'," & _
                              "CONVERT(smalldatetime, '" & vENTRY_DT & "', 103)," & _
                              " '" & cls00Regional.String_Filter(vSubCode) & "" & "'," & _
                              "'" & cls00Regional.String_Filter(vSubClass) & "','" & cls00Regional.String_Filter(vItemCode) & "','" & cls00Regional.String_Filter(vContID) & "','" & cls00Regional.String_Filter(vContName) & "')"
        End If

        If cls00Connection.UpdateDataZW(vRsStr) = False Then
            Throw New Exception("insert into transaction error !")
        End If
    End Sub
    'finish
    Public Sub pRecalculateHPAG_By_SubClass(ByVal vHP_AC As String)
        If vHP_AC = "" Then Exit Sub
        cls00Connection.UpdateDataZW(" UPDATE HPAGMAST01 SET  LoanAmtRecv=(SELECT SUM(ISNULL(DEBIT_BASE,0)) AS DEBIT FROM HPAGTran01 WHERE SUB_CLASS='AGFN-LOAN-AMT'  AND  HP_AC='" & vHP_AC & "' ) WHERE HP_AC='" & vHP_AC & "' ")
        cls00Connection.UpdateDataZW(" UPDATE HPAGMAST01 SET  LoanAmtPaid=(SELECT SUM(ISNULL(CREDIT_BASE,0)) AS CREDIT FROM HPAGTran01 WHERE SUB_CLASS = 'AGFN-LOAN-AMT'  AND  HP_AC='" & vHP_AC & "' ) WHERE HP_AC='" & vHP_AC & "' ")
        cls00Connection.UpdateDataZW(" UPDATE HPAGMAST01 SET  ContraDistOS=(SELECT SUM(ISNULL(DEBIT_BASE,0)) -SUM(ISNULL(CREDIT_BASE,0))  FROM HPAGTran01 WHERE SUB_CLASS LIKE 'AGDL-CONTRA-%'  AND  HP_AC='" & vHP_AC & "' ) WHERE HP_AC='" & vHP_AC & "' ")
        cls00Connection.UpdateDataZW(" UPDATE HPAGMAST01 SET  TopUpAmt=(SELECT SUM(ISNULL(DEBIT_BASE,0)) -SUM(ISNULL(CREDIT_BASE,0))  FROM HPAGTran01 WHERE SUB_CLASS LIKE 'AGFN-CONTRA-TOP-UP'  AND  HP_AC='" & vHP_AC & "' ) WHERE HP_AC='" & vHP_AC & "' ")


    End Sub

    Public Sub pCheckPayvRecvAutoClose(ByVal vHP_AC As String)
        If vHP_AC = "" Then Exit Sub

        Dim vDsHPACDet As DataSet = cls00Connection.getDataSetZW("SELECT hp_ac,Code,finance,Deal_code,Sls_code FROM HPAGMAST01 Where HP_AC='" & cls00Regional.String_Filter(vHP_AC) & "' ")
        'Update HPAGMAST01 before Execute checks
        Dim sqlStr As String = "update  HPAGMAST01 set FinCommDue=(select isnull(sum(CommDue),0) as Total from HPAG_FINCODEALER where subType='FINANCE' and FINCODE='" & cls00Regional.String_Filter(GetDsValue(vDsHPACDet, "Finance")) & "' AND HP_AC='" & cls00Regional.String_Filter(vHP_AC) & "') WHERE HP_AC='" & cls00Regional.String_Filter(vHP_AC) & "' "
        sqlStr = sqlStr & " update  HPAGMAST01 set FinCommPaid=(select isnull(sum(CommPaid),0) as Total from HPAG_FINCODEALER where subType='FINANCE' and FINCODE='" & cls00Regional.String_Filter(GetDsValue(vDsHPACDet, "Finance")) & "' AND HP_AC='" & cls00Regional.String_Filter(vHP_AC) & "')  WHERE HP_AC='" & cls00Regional.String_Filter(vHP_AC) & "' "
        sqlStr = sqlStr & " update  HPAGMAST01 set DealerCommDue=(select isnull(sum(CommDue),0) as Total from HPAG_FINCODEALER where subType='DEALER' and DEALERCODE='" & cls00Regional.String_Filter(GetDsValue(vDsHPACDet, "Deal_code")) & "' AND HP_AC='" & cls00Regional.String_Filter(vHP_AC) & "')  WHERE HP_AC='" & cls00Regional.String_Filter(vHP_AC) & "' "
        sqlStr = sqlStr & " update  HPAGMAST01 set DealerCommPaid=(select isnull(sum(CommPaid),0) as Total from HPAG_FINCODEALER where subType='DEALER' and DEALERCODE='" & cls00Regional.String_Filter(GetDsValue(vDsHPACDet, "Deal_code")) & "' AND HP_AC='" & cls00Regional.String_Filter(vHP_AC) & "')  WHERE HP_AC='" & cls00Regional.String_Filter(vHP_AC) & "' "
        sqlStr = sqlStr & " update  HPAGMAST01 set SalesCommDue=(select isnull(sum(CommDue),0) as Total from HPAG_FINCODEALER where subType='SALESMAN' and DEALERCODE='" & cls00Regional.String_Filter(GetDsValue(vDsHPACDet, "SLS_Code")) & "' AND HP_AC='" & cls00Regional.String_Filter(vHP_AC) & "')  WHERE HP_AC='" & cls00Regional.String_Filter(vHP_AC) & "' "
        sqlStr = sqlStr & " update  HPAGMAST01 set SalesCommPaid=(select isnull(sum(CommPaid),0) as Total from HPAG_FINCODEALER where subType='SALESMAN' and DEALERCODE='" & cls00Regional.String_Filter(GetDsValue(vDsHPACDet, "SLS_Code")) & "' AND HP_AC='" & cls00Regional.String_Filter(vHP_AC) & "')  WHERE HP_AC='" & cls00Regional.String_Filter(vHP_AC) & "' "
        cls00Connection.UpdateDataZW(sqlStr)

        Dim vDsHPAC As DataSet = cls00Connection.getDataSetZW("SELECT hp_ac,code,ac_status,CLOSEDATE,LoanAmtRecv,LoanAmtPaid,FinCommDue,FinCommPaid,DealerCommDue,DealerCommPaid,SalesCommDue,SalesCommPaid FROM [HPAGMAST01] WHERE HP_AC='" & cls00Regional.String_Filter(vHP_AC) & "' ")
        If vDsHPAC.Tables(0).Rows.Count > 0 Then
            Dim CheckOK As Integer = 0
            If Val(GetDsValue(vDsHPAC, "LoanAmtRecv")) = Val(GetDsValue(vDsHPAC, "LoanAmtPaid")) Then CheckOK = CheckOK + 1
            If Val(GetDsValue(vDsHPAC, "FinCommPaid")) >= Val(GetDsValue(vDsHPAC, "FinCommDue")) Then CheckOK = CheckOK + 1
            If Val(GetDsValue(vDsHPAC, "DealerCommPaid")) >= Val(GetDsValue(vDsHPAC, "DealerCommDue")) Then CheckOK = CheckOK + 1
            If Val(GetDsValue(vDsHPAC, "SalesCommPaid")) >= Val(GetDsValue(vDsHPAC, "SalesCommDue")) Then CheckOK = CheckOK + 1
            If CheckOK = 4 Then
                'CLOSEDATE Latest Transaction Date
                Dim vDsHPAGTransDate As DataSet = cls00Connection.getDataSetZW("SELECT top 1 journal_dt FROM HPAGTran01 WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_AC) & "' ORDER BY journal_dt desc")
                If vDsHPAGTransDate.Tables(0).Rows.Count > 0 Then
                    'GetDsValue(vDsHPAGTransDate,"Journal_dt")
                    'ac_status = C
                    cls00Connection.UpdateDataZW(" UPDATE HPAGMAST01 SET CLOSEDATE=CONVERT(smalldatetime, '" & GetDsValue(vDsHPAGTransDate, "Journal_dt") & "', 103) ,AC_STATUS='C' WHERE HP_AC='" & vHP_AC & "' ")
                End If
                vDsHPAGTransDate.Clear()
                vDsHPAGTransDate.Dispose()
            Else
                'CLOSEDATE Latest Transaction Date
                Dim vDsHPAGTransDate As DataSet = cls00Connection.getDataSetZW("SELECT top 1 journal_dt FROM HPAGTran01 WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_AC) & "' ORDER BY journal_dt desc")
                If vDsHPAGTransDate.Tables(0).Rows.Count > 0 Then
                    'GetDsValue(vDsHPAGTransDate,"Journal_dt")
                    'ac_status = C
                    cls00Connection.UpdateDataZW(" UPDATE HPAGMAST01 SET CLOSEDATE=NULL ,AC_STATUS='O' WHERE HP_AC='" & vHP_AC & "' ")
                End If
                vDsHPAGTransDate.Clear()
                vDsHPAGTransDate.Dispose()
            End If
        End If
        vDsHPAC.Clear()
        vDsHPAC.Dispose()

    End Sub

    Public Sub m05HAG_UpdateCommPaid(ByVal pInvNo As String)
        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT B.VoucherNumber, B.RefType, B.RefSqlCode FROM m02Sales A Left Outer Join m02SalesDet B On A.VoucherNumber=B.VoucherNumber WHERE A.VoucherNumber='" & cls00Regional.String_Filter(pInvNo) & "' And A.PostStatus='P' And B.SubCode='AGFC' ")
        If RowCount(dsTmp) > 0 Then
            cls00Connection.UpdateData("Update [" & vpSqlDatabaseZW & "].DBO.HPAG_FINCODEALER SET COMMPAID=(SELECT SUM(A.AppliedBase) FROM m02RecvDet A Inner Join m02Recv B On A.VoucherNumber=B.VoucherNumber " & _
                                         " WHERE A.RefType='" & cls00Regional.String_Filter(pInvNo) & "' And B.PostStatus='P') WHERE Code=" & Val(GetDsValue(dsTmp, "RefSqlCode")))
        End If

        dsTmp.Clear()
        dsTmp.Dispose()
    End Sub

    Public Sub m05HAG_SalesAGFCUpdate(ByVal pAction As String, ByVal pVoucherNumber As String, ByVal pDetCode As Integer)
        Try
            If pAction = "U" Then
                cls00Connection.UpdateDataZW("UPDATE HPAG_FINCODEALER SET InvNo='" & cls00Regional.String_Filter(pVoucherNumber) & "' WHERE Code=" & pDetCode)
            ElseIf pAction = "R" Then
                cls00Connection.UpdateDataZW("UPDATE HPAG_FINCODEALER SET InvNo='' WHERE Code=" & pDetCode)
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub HPAG_FINCODEALER_CommPaid(ByVal Refsql As String)
        Try

            Dim commPaidAmt As Double = 0
            Dim commPaidAppliedAmt As Double = 0


            Dim sql = "Select isNUll ( SUM( isnull (commPaid, 0) ) , 0)  commPaid  ,  isNUll ( SUM( isnull (commPaidApplied, 0) ) , 0)  commPaidApplied   from (
                                   select  isnull ( sum(isnull(ValueBase,0))  , 0 )  * - 1 as commPaid ,   isnull ( sum(isnull(AppliedBase,0))  , 0 )  * - 1 as commPaidApplied ,'Payable' as T
                                   from m02PayableDet where RefSQLID=" & Val(Refsql) & " and 
                                   (Select Top 1 PostStatus From m02Payable where VoucherNumber = m02PayableDet.VoucherNumber )  = 'P' 
                                   Union
                                   select  isnull ( sum(isnull(ValueBase,0))  , 0 ) as commPaid  ,  isnull ( sum(isnull(AppliedBase,0))  , 0 ) as commPaidApplied ,'PAYV' as T
                                   from m02payvdet where RefSQLID=" & Val(Refsql) & " and
                                   (Select Top 1 PostStatus From m02payv where VoucherNumber = m02payvdet.VoucherNumber )  = 'P' 
                                   Union
                                   select  isnull ( sum(isnull(ValueBase,0))  , 0 ) as commPaid ,  isnull ( sum(isnull(AppliedBase,0))  , 0 )  as commPaidApplied ,'SALES' as T
                                   from m02SalesDet where RefSqlCode=" & Val(Refsql) & " and 
                                   (Select Top 1 PostStatus From m02Sales where VoucherNumber = m02SalesDet.VoucherNumber )  = 'P' 
                                   Union
                                   select  isnull (  sum(isnull(ValueBase,0))  , 0 )  as commPaid , isnull ( sum(isnull(AppliedBase,0))  , 0 )   as commPaidApplied ,'RECV' as T
                                   from m02RecvDet where RefSQLID=" & Val(Refsql) & " and
                                   (Select Top 1 PostStatus From m02Recv where VoucherNumber = m02RecvDet.VoucherNumber )  = 'P' ) A  "

            Using dsCommPaid = cls00Connection.getDataSet(sql)
                If RowCount(dsCommPaid) > 0 Then
                    commPaidAmt = Format2Value(GetDsValue(dsCommPaid, "commPaid"))
                    commPaidAppliedAmt = Format2Value(GetDsValue(dsCommPaid, "commPaidApplied"))
                End If
            End Using

            cls00Connection.UpdateDataZW("update HPAG_FINCODEALER set CommPaidApplied=" & commPaidAppliedAmt & ",CommPaid=" & commPaidAmt &
                                         " where code=" & Val(Refsql))

        Catch ex As Exception
            Throw ex

        End Try

    End Sub


    Public Function GetHPAG_AC(ByVal finance As String, ByVal dealer As String, ByVal agmt_dt As Date, ByVal isPrompt As Boolean) As String
        Dim MStrim As String = "", LSNUMHPAG_AC As String
        Dim ds As DataSet = cls00Connection.getDataSetZW("SELECT NUMHPAG_AC,AgencyDocPrefix FROM hpcomphp" & vpScreenType & "")
        If GetDsValue(ds, "AgencyDocPrefix") <> "" Then
            Dim agencyDocPrefix As String = GetDsValue(ds, "AgencyDocPrefix")
            If agencyDocPrefix.Contains("[FINMAINCODE]") Then
                Dim finMainCode As String = cls00Common.pGetFiledValue("hpbank88", "MainFinCode", "CODE", finance, vpConnStrZW88)
                If finMainCode.Equals(String.Empty) Then
                    If isPrompt Then MsgBox("Invalid Main Code for [" & finance & "]")
                    Return ""
                End If
                agencyDocPrefix = agencyDocPrefix.Replace("[FINMAINCODE]", finMainCode)
            End If

            If agencyDocPrefix.Contains("[DEALERPREFIX]") Then
                Dim dealerPrefix As String = cls00Common.pGetFiledValue("hpdssb88", "Prefix", "CODE", dealer, vpConnStrZW88)
                If dealerPrefix.Equals(String.Empty) Then
                    If isPrompt Then MsgBox("Invalid Prefix for [" & dealer & "]")
                    Return ""
                End If
                agencyDocPrefix = agencyDocPrefix.Replace("[DEALERPREFIX]", dealerPrefix)
            End If

            MStrim = agencyDocPrefix
        End If

        LSNUMHPAG_AC = IIf(GetDsValue(ds, "NUMHPAG_AC") = "", "1", Trim(Str(GetDsValue(ds, "NUMHPAG_AC"))))
        ds.Clear() : ds.Dispose()

        If vppIsHPAGRunningNoResetByMonth Then
            Dim period As String = agmt_dt.ToString(GSRunHpAgency_prefix.Replace("M", "").Replace("D", "").Replace("Y", "y"))
            Dim prefix As String = MStrim & period
            Return cls00DocControl.DocControl_AddNew(prefix, GIRunHp_width, GSHpAgencyDeliminator, agmt_dt.ToString("MM"))
        Else
            Return MStrim & Format(agmt_dt, Replace(GSRunHpAgency_prefix, "Y", "y")) & GSHpAgencyDeliminator & Format(Val(LSNUMHPAG_AC), Replace(Space$(GSRunHpAgency_width), Space$(1), "0"))
        End If
    End Function

End Class

