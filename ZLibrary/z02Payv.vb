Imports ZSelection
Imports System.IO
Imports System.Data.SqlClient
Imports System.Drawing
Imports Z05BD
Imports System.Windows.Forms

Public Class z02Payv
    Function m02Payv_BankStatus(ByVal pVoucherNumber As String) As String
        m02Payv_BankStatus = ""
        Try
            Dim vDsTemp As New DataSet
            vDsTemp = cls00Connection.getDataSet("SELECT BankStatus FROM m02Payv WHERE " &
                "VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' ", vpConnStr)

            If vDsTemp.Tables(0).Rows.Count <= 0 Then
                m02Payv_BankStatus = ""
            Else
                m02Payv_BankStatus = vDsTemp.Tables(0).Rows(0)!BankStatus.ToString
            End If
            vDsTemp.Clear()
            vDsTemp.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Sub Update_PAYV(ByVal pDsHeader As DataSet, ByVal pDsDetail As DataSet, ByVal pAction As String, ByVal I As Integer)
        Try
            Update_PAYV(pDsHeader, pDsDetail, pAction, I, True)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub Update_PAYV(ByVal pDsHeader As DataSet, ByVal pDsDetail As DataSet, ByVal pAction As String, ByVal I As Integer, ByVal pPrompt As Boolean)
        Try
            Dim vModuleX As String = ""
            With pDsDetail
                Select Case .Tables(0).Rows(I)!SubCode.ToString
                    Case "APIN"
                        Call cls02Payable.Payable_RecalculateHeader_Payv_Jrnv(.Tables(0).Rows(I)!RefType.ToString)

                        If cls02Payable.Payable_Exist_Sub_Armotization(GetDsValue(pDsDetail, "RefType", I)) Then
                            ' is armotization payable

                            Dim SqlString As String = "Select B.*, A.CustCode As HdrCustCode, A.SalesDate from m02Payable A left outer join m02PayableDet B on A.VoucherNumber = B.VoucherNumber where A.VoucherNumber = '" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "' " &
                            " AND A.PostStatus = 'P' "

                            Dim dsPayable As DataSet = cls00Connection.getDataSet(SqlString)
                            Call pCalAPnHPCMComm(GetDsValue(dsPayable, "SubCode"), GetDsValue(dsPayable, "RefType"), pDsHeader, pDsDetail, I, dsPayable, pAction)
                        End If


                        Using Ds = cls00Connection.getDataSet("SELECT DocuType, DocuID, DocuSubType, DocuSubID,AppliedBase,BalanceBase FROM m02Payable A WHERE VoucherNumber=N'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "' 
                                                                   AND DocuID <> '' AND DocuType IN ('FLIN', 'FLOT', 'TRLE','HPMS') ")
                            If RowCount(Ds) > 0 Then
                                Select Case GetDsValue(Ds, "DocuType")
                                    Case "FLIN"
                                        If GSAccrualBasic Then cls05FT.pRecalculateFlIN_By_SubClass(GetDsValue(Ds, "DocuID"))
                                    Case "FLOT"
                                        If GSAccrualBasic Then cls05FT.pRecalculateFlOT_By_SubClass(GetDsValue(Ds, "DocuID"))
                                    Case "TRLE"
                                        If pAction = "U" Then
                                            Call cls02Tradeline.PAYV_TrustReceiptUpdate(GetDsValue(pDsDetail, "VoucherNumber", I), GetDsValue(Ds, "DocuSubID"), CDate(GetDsValue(pDsHeader, "PaymentDate")), Val(GetDsValue(pDsDetail, "ValueOriginal", I)))
                                        ElseIf pAction = "R" Then
                                            Call cls02Tradeline.PAYV_TrustReceiptReverse(GetDsValue(pDsDetail, "VoucherNumber", I), GetDsValue(Ds, "DocuSubID"))
                                        End If
                                    Case "HPMS"
                                        If GetDsValue(Ds, "DocuSubType") = "HPDL" Then
                                            If pAction = "U" Then
                                                cls00Connection.UpdateDataZW("UPDATE HPMast_Ex01 set DelCommPaid = " & (Val(GetDsValue(Ds, "AppliedBase")) - Val(GetDsValue(Ds, "BalanceBase"))) & " Where HP_AC = '" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "'")
                                            ElseIf pAction = "R" Then
                                                cls00Connection.UpdateDataZW("UPDATE HPMast_Ex01 set DelCommPaid = 0 Where HP_AC = '" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "'")
                                            End If
                                        End If
                                End Select
                            End If
                        End Using
                        Using dsDepo As DataSet = cls00Connection.getDataSet("WITH APIN as (Select A.CustCode,B.LedgerCode,B.SubLedgerCode from m02Payable A inner join m02PayableDet B ON A.VoucherNumber = B.VoucherNumber 
                                                                                                Where A.VoucherNumber = '" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "' )
                                                                              Select DepositNo from m02Deposit depo  INNER JOIN APIN On depo.CustCode =APIN.CustCode AND depo.Ledger = APIN.LedgerCode And depo.SubLedger = APIN.SubLedgerCode")
                            If RowCount(dsDepo) > 0 Then
                                If Val(GetDsValue(pDsDetail, "AppliedBase", I)) >= 0 And Val(GetDsValue(pDsDetail, "AppliedOriginal", I)) >= 0 Then
                                    Call cls02Deposit.m02DepositTrans_DEPO_Update(pAction, GetDsValue(dsDepo, "DepositNo"), "PAYV", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "PaymentDate"), GetDsValue(pDsDetail, "Description", I), 0, 0, Val(GetDsValue(pDsDetail, "AppliedBase", I)), Val(GetDsValue(pDsDetail, "AppliedOriginal", I)), GetDsValue(pDsDetail, "Currency", I), Val(GetDsValue(pDsDetail, "Code", I)))
                                Else
                                    Call cls02Deposit.m02DepositTrans_DEPO_Update(pAction, GetDsValue(dsDepo, "DepositNo"), "PAYV", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "PaymentDate"), GetDsValue(pDsDetail, "Description", I), -1 * Val(GetDsValue(pDsDetail, "AppliedBase", I)), -1 * Val(GetDsValue(pDsDetail, "AppliedOriginal", I)), 0, 0, GetDsValue(pDsDetail, "Currency", I), Val(GetDsValue(pDsDetail, "Code", I)))
                                End If
                            End If
                        End Using
                    Case "ARCN"
                        If pAction = "U" Then
                            Call pGenerateARCNJournal(Val(GetDsValue(pDsDetail, "CODE", I)))
                        ElseIf pAction = "R" Then
                            Call pReverseARCNJournal(GetDsValue(pDsDetail, "VoucherNumber", I), Val(GetDsValue(pDsDetail, "CODE", I)))
                        End If
                    Case "AGFN", "AGDL", "AGSL"
                        Call cls05HAG.VHP01_HPAGTran01_UPDATE(GetDsValue(pDsDetail, "RefType", I), "P", GetDsValue(pDsDetail, "VoucherNumber", I), CDate(GetDsValue(pDsHeader, "PaymentDate")), Val(GetDsValue(pDsDetail, "ValueBase", I)),
                                                                Val(GetDsValue(pDsDetail, "GSTBase", I)), GetDsValue(pDsHeader, "Cheque"), CDate(GetDsValue(pDsHeader, "ChequeDate")), Left(GetDsValue(pDsDetail, "Description", I), 500), "PV", pAction, GetDsValue(pDsDetail, "SUBCODE", I), IIf(IsDate(GetDsValue(pDsHeader, "EntryDate")) = False, CDate(GetDsValue(pDsHeader, "PaymentDate")), GetDsValue(pDsHeader, "EntryDate")), GetDsValue(pDsDetail, "subcode", I) & "", GetDsValue(pDsDetail, "ItemCode", I) & "", GetDsValue(pDsDetail, "ITEMSUBCODE", I) & "", GetDsValue(pDsHeader, "CustomerCodeAcc"), GetDsValue(pDsHeader, "PaymentToAcc"), GetDsValue(pDsHeader, "CheqRtrnSourceID"))
                        cls05HAG.pRecalculateHPAG_By_SubClass(GetDsValue(pDsDetail, "RefType", I))
                        If pAction = "U" Then
                            'Get Latest Date with SQLCode and SubClass
                            Dim vDsTransDebitDate As DataSet = cls00Connection.getDataSetZW("SELECT TOP 1 * FROM HPAGTran01 WHERE SUB_CLASS='AGFN-LOAN-AMT' AND CREDIT_BASE = 0 AND HP_AC='" & GetDsValue(pDsDetail, "RefType", I) & "' ORDER BY JOURNAL_DT DESC,CODE DESC")
                            Dim vDsTransCreditDate As DataSet = cls00Connection.getDataSetZW("SELECT TOP 1 * FROM HPAGTran01 WHERE SUB_CLASS='AGFN-LOAN-AMT' AND DEBIT_BASE = 0 AND HP_AC='" & GetDsValue(pDsDetail, "RefType", I) & "' ORDER BY JOURNAL_DT DESC,CODE DESC")
                            If vDsTransDebitDate.Tables(0).Rows.Count > 0 Then
                                cls00Connection.UpdateDataZW("update hpagmast01 set LoanRecvDate=" & cls00Regional.String_SQLDate(GetDsValue(vDsTransDebitDate, "JOURNAL_DT")) & ", LoanRecvChqDate = " & cls00Regional.String_SQLDate(GetDsValue(vDsTransDebitDate, "CHQ_Dt")) & " where HP_AC='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "'")
                            End If
                            If vDsTransCreditDate.Tables(0).Rows.Count > 0 Then
                                cls00Connection.UpdateDataZW("update hpagmast01 set LoanPaidDate=" & cls00Regional.String_SQLDate(GetDsValue(vDsTransCreditDate, "JOURNAL_DT")) & ", LoanPaidChqDate = " & cls00Regional.String_SQLDate(GetDsValue(vDsTransCreditDate, "CHQ_Dt")) & " where HP_AC='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "'")
                            End If
                            vDsTransDebitDate.Clear()
                            vDsTransDebitDate.Dispose()
                            vDsTransCreditDate.Clear()
                            vDsTransCreditDate.Dispose()

                        ElseIf pAction = "R" Then
                            Dim vDsTransDebitDate As DataSet = cls00Connection.getDataSetZW("SELECT TOP 1 * FROM HPAGTran01 WHERE SUB_CLASS='AGFN-LOAN-AMT' AND CREDIT_BASE = 0 AND HP_AC='" & GetDsValue(pDsDetail, "RefType", I) & "' ORDER BY JOURNAL_DT DESC,CODE DESC")
                            Dim vDsTransCreditDate As DataSet = cls00Connection.getDataSetZW("SELECT TOP 1 * FROM HPAGTran01 WHERE SUB_CLASS='AGFN-LOAN-AMT' AND DEBIT_BASE = 0 AND HP_AC='" & GetDsValue(pDsDetail, "RefType", I) & "' ORDER BY JOURNAL_DT DESC,CODE DESC")
                            If vDsTransDebitDate.Tables(0).Rows.Count > 0 Then
                                cls00Connection.UpdateDataZW("update hpagmast01 set LoanRecvDate=" & cls00Regional.String_SQLDate(GetDsValue(vDsTransDebitDate, "JOURNAL_DT")) & ", LoanRecvChqDate = " & cls00Regional.String_SQLDate(GetDsValue(vDsTransDebitDate, "CHQ_Dt")) & " where HP_AC='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "'")
                            End If
                            If vDsTransCreditDate.Tables(0).Rows.Count > 0 Then
                                cls00Connection.UpdateDataZW("update hpagmast01 set LoanPaidDate=" & cls00Regional.String_SQLDate(GetDsValue(vDsTransCreditDate, "JOURNAL_DT")) & ", LoanPaidChqDate = " & cls00Regional.String_SQLDate(GetDsValue(vDsTransCreditDate, "CHQ_Dt")) & " where HP_AC='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "'")
                            End If
                            vDsTransDebitDate.Clear()
                            vDsTransDebitDate.Dispose()
                            vDsTransCreditDate.Clear()
                            vDsTransCreditDate.Dispose()

                            Dim vDsHPAGMast As DataSet = cls00Connection.getDataSetZW("SELECT * FROM HPAGMAST01 WHERE HP_AC='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "' ")
                            If Val(GetDsValue(vDsHPAGMast, "LoanAmtRecv")) = 0 Or GetDsValue(vDsHPAGMast, "LoanAmtRecv") = "" Then
                                cls00Connection.UpdateDataZW("update hpagmast01 set LoanRecvDate=null, LoanRecvChqDate=null where HP_AC='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "'")
                            End If
                            If Val(GetDsValue(vDsHPAGMast, "LoanAmtPaid")) = 0 Or GetDsValue(vDsHPAGMast, "LoanAmtRecv") = "" Then
                                cls00Connection.UpdateDataZW("update hpagmast01 set LoanPaidDate=null, LoanPaidChqDate=null where HP_AC='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "'")
                            End If
                            vDsHPAGMast.Clear()
                            vDsHPAGMast.Dispose()
                        End If

                        If Val(GetDsValue(pDsDetail, "RefSQLID", I)) <> 0 Then
                            cls05HAG.HPAG_FINCODEALER_CommPaid(GetDsValue(pDsDetail, "RefSQLID", I))
                        End If
                        '    Dim dsCommPaid, dsCommPaidApplied As New DataSet
                        '    dsCommPaid = cls00Connection.getDataSet("select sum(isnull(ValueBase,0)) as commPaid from m02payvdet where RefSQLID=" & Val(Val(GetDsValue(pDsDetail, "RefSQLID", I))) & " and voucherNumber in (select voucherNumber from m02payv where PostStatus ='P' )")
                        '    dsCommPaidApplied = cls00Connection.getDataSet("select sum(isnull(AppliedBase,0)) as commPaidApplied from m02payvdet where RefSQLID=" & Val(Val(GetDsValue(pDsDetail, "RefSQLID", I))) & " and voucherNumber in (select voucherNumber from m02payv where PostStatus ='P' )")
                        '    Dim commPaidAmt As Double = 0, commPaidAppliedAmt As Double = 0
                        '    If RowCount(dsCommPaid) > 0 Then commPaidAmt = Val(GetDsValue(dsCommPaid, "commPaid"))
                        '    If RowCount(dsCommPaidApplied) > 0 Then commPaidAppliedAmt = Val(GetDsValue(dsCommPaidApplied, "commPaidApplied"))
                        '    cls00Connection.UpdateDataZW("update HPAG_FINCODEALER set CommPaidApplied=" & commPaidAppliedAmt & ",CommPaid=" & commPaidAmt & " where code=" & Val(GetDsValue(pDsDetail, "RefSQLID", I)))
                        'End If
                    Case "HPLN"
                        Try
                            Call cls00Common.SetScreenType(cls00Common.pGetFiledValue("HPMast01", "ScreenType", "HP_AC", GetDsValue(pDsDetail, "RefType", I), vpConnStrZW))

                            Call cls05HP.VHP01_HPLNREL01_UPDATE(pAction, GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "SUBCODE", I), "PAYV", GetDsValue(pDsDetail, "subtype", I), GetDsValue(pDsDetail, "VoucherNumber", I), CDate(GetDsValue(pDsHeader, "PaymentDate")), Val(GetDsValue(pDsDetail, "ValueBase", I)),
                                                            GetDsValue(pDsDetail, "GST", I), Val(GetDsValue(pDsDetail, "GSTRATE", I)), Val(GetDsValue(pDsDetail, "GstBase", I)), Val(GetDsValue(pDsDetail, "AppliedBase", I)), GetDsValue(pDsDetail, "Description", I), GetDsValue(pDsDetail, "ItemCode", I))
                            Call pUpdatePayvJournal(pAction, GetDsValue(pDsDetail, "RefType", I), Val(GetDsValue(pDsDetail, "Code", I)), GetDsValue(pDsDetail, "RefDoc", I), GetDsValue(pDsHeader, "PaymentDate"))
                            Call pUpdateRecvJournal(pAction, GetDsValue(pDsDetail, "RefType", I), Val(GetDsValue(pDsDetail, "Code", I)), GetDsValue(pDsDetail, "RefDoc", I), GetDsValue(pDsHeader, "PaymentDate"))

                        Catch ex As Exception
                            Throw ex
                        Finally
                            cls00Common.ResetScreenType()
                        End Try
                    Case "HPCM"
                        Call cls05HP.VHP01_HPLNREL01_UPDATE(pAction, GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "SUBCODE", I), "PAYV", GetDsValue(pDsDetail, "subtype", I), GetDsValue(pDsDetail, "VoucherNumber", I), CDate(GetDsValue(pDsHeader, "PaymentDate")), Val(GetDsValue(pDsDetail, "ValueBase", I)),
                                                            GetDsValue(pDsDetail, "GST", I), Val(GetDsValue(pDsDetail, "GSTRATE", I)), Val(GetDsValue(pDsDetail, "GstBase", I)), Val(GetDsValue(pDsDetail, "AppliedBase", I)), GetDsValue(pDsDetail, "Description", I), GetDsValue(pDsDetail, "ItemSubCode", I))
                        If GetDsValue(pDsDetail, "ItemCode", I) <> "" Then
                            Dim dsCostType As New DataSet
                            dsCostType = cls00Connection.getDataSetZW88("select * from HPCTYP88 where type='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "ItemCode", I)) & "'")
                            If RowCount(dsCostType) > 0 Then
                                Call pCalnUpdateCommBasedOnSubClass(GetDsValue(dsCostType, "SubClass"), GetDsValue(pDsDetail, "RefType", I))
                            End If
                            dsCostType.Clear()
                            dsCostType.Dispose()
                        End If
                    Case "LUMS"
                        cls05LU.VHP01_HPLUMS01_UPDATE(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsHeader, "PaymentDate"), GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "ContactType"), GetDsValue(pDsHeader, "CustomerCode"), GetDsValue(pDsHeader, "PaymentTo"), "", GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsDetail, "ITEMSUBCODE", I), GetDsValue(pDsDetail, "Description", I), 0, 0, 0, 0, 0, "PAYV", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "staffid"), GetDsValue(pDsHeader, "EntryDate"), GetDsValue(pDsHeader, "LastAddEditStaff"), GetDsValue(pDsHeader, "LastAddEdit"), pAction, "PAYV", Val(GetDsValue(pDsDetail, "ValueBase", I)), "LUMS", GetDsValue(pDsHeader, "Cheque"))
                        Call cls05LU.pRecalculate_LUMS_New(GetDsValue(pDsDetail, "RefType", I))

                    Case "LWCS", "STCS"
                        Call cls08Law.CaseDisb_LWCS(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "CostCode", I), GetDsValue(pDsDetail, "Quantity", I), GetDsValue(pDsDetail, "ValueBase", I), "PAYV", pAction)
                    Case "LWCL", "STCL"
                        Call cls08Law.Case_Header("PAYV", GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "ValueBase", I), pAction)
                    Case "PROJ"
                        'PROJ + SubContract + Retention, No Transaction
                        If Trim$(GetDsValue(pDsDetail, "SubType", I)) = "SC" And Trim$(GetDsValue(pDsDetail, "SubContractID", I)) <> "" And Trim$(GetDsValue(pDsDetail, "ClaimReten", I)) = "R" Then
                            'Else needed
                        Else
                            Select Case pAction
                                Case "U"
                                    'Get the Project Transaction Description
                                    Dim vUpdateDesc As String
                                    vUpdateDesc = Left(GetDsValue(pDsHeader, "PaymentToAcc"), 20) & " " &
                                                    GetDsValue(pDsDetail, "Description", I)

                                    '[DESC] Pass in values for SrcModule & SrcSqlCode field
                                    Call cls12Project.ProjectTrans_Add(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsDetail, "CostCode", I), GetDsValue(pDsHeader, "GlPeriod"), GetDsValue(pDsHeader, "CalendarPeriod"),
                                                            "PAYV", GetDsValue(pDsHeader, "PaymentDate"), GetDsValue(pDsDetail, "VoucherNumber", I), GetDsValue(pDsDetail, "SubType", I), GetDsValue(pDsHeader, "ContactTypeAcc"),
                                                            GetDsValue(pDsHeader, "CustomerCodeAcc"), vUpdateDesc, GetDsValue(pDsDetail, "UnitMs", I), Val(GetDsValue(pDsDetail, "Quantity", I)),
                                                            Val(GetDsValue(pDsDetail, "ValueOriginal", I)), , , "PAYV", GetDsValue(pDsDetail, "code", I), Val(GetDsValue(pDsDetail, "ExchangeRate", I)))
                                Case "R"
                                    Call cls12Project.ProjectTrans_Delete(GetDsValue(pDsDetail, "VoucherNumber", I))
                            End Select


                            '[DESC] Update SubCon VO PaidValue when SubCon + Claim + VO selected
                            If Trim$(GetDsValue(pDsDetail, "SubType", I)) = "SC" And Trim$(GetDsValue(pDsDetail, "SubContractID", I)) <> "" And
                                Trim$(GetDsValue(pDsDetail, "ClaimReten", I)) = "C" And Trim$(GetDsValue(pDsDetail, "VONumber", I)) <> "" Then
                                Call cls12Project.pUpdateVOPaidValue(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsHeader, "CustomerCode") & "",
                                    GetDsValue(pDsDetail, "VONumber", I), GetDsValue(pDsDetail, "SubContractID", I), Val(GetDsValue(pDsDetail, "AppliedBase", I)), pAction)
                            End If
                        End If
                        'Create data to targeted database when auto posting flag is Y
                        If vppVenInvAutopostProj = "Y" Then
                        End If
                        '--------------------------------------------------------------
                        If Trim$(GetDsValue(pDsDetail, "SubType", I)) = "SC" And Trim$(GetDsValue(pDsDetail, "SubContractID", I)) <> "" Then
                            Call cls12Project.m12SubContract_Recal_Paid(GetDsValue(pDsDetail, "SubContractID", I))
                        End If
                    Case "VEPU"
                        Call cls05ZWheels.VHP01_HPVPTS01_UPDATE(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "subcode", I), "P", GetDsValue(pDsDetail, "VoucherNumber", I), CDate(GetDsValue(pDsHeader, "PaymentDate")), Val(GetDsValue(pDsDetail, "AppliedBase", I)), GetDsValue(pDsHeader, "Cheque"), CDate(GetDsValue(pDsHeader, "ChequeDate")), GetDsValue(pDsDetail, "Description", I), "ZA", pAction, "PAYV", IIf(IsDate(pDsHeader.Tables(0).Rows(0)!EntryDate), GetDsValue(pDsHeader, "PaymentDate"), GetDsValue(pDsHeader, "EntryDate")), Val(GetDsValue(pDsDetail, "AppliedOriginal", I)), GetDsValue(pDsDetail, "CURRENCY", I), GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsHeader, "PaymentTo"))   'ValueBase ->AppliedBase ValueOriginal->AppliedOriginal  '[CHENGWENKAI]ST201305-120 1012 25052013
                        Call cls05VT.pRecalculateStockMaster(GetDsValue(pDsDetail, "RefType", I))

                    Case "VESL"
                        Call cls05ZWheels.VHP01_HPVPTS01_UPDATE(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "subcode", I), "R", GetDsValue(pDsDetail, "VoucherNumber", I), CDate(GetDsValue(pDsHeader, "PaymentDate")), -Val(GetDsValue(pDsDetail, "AppliedBase", I)), GetDsValue(pDsHeader, "Cheque"), CDate(GetDsValue(pDsHeader, "ChequeDate")), GetDsValue(pDsDetail, "Description", I), "ZA", pAction, "PAYV", IIf(IsDate(pDsHeader.Tables(0).Rows(0)!EntryDate), GetDsValue(pDsHeader, "PaymentDate"), GetDsValue(pDsHeader, "EntryDate")), -Val(GetDsValue(pDsDetail, "AppliedOriginal", I)), GetDsValue(pDsDetail, "CURRENCY", I), GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsHeader, "PaymentTo"))  'ValueBase ->AppliedBase ValueOriginal->AppliedOriginal  '[CHENGWENKAI]ST201305-120 1012 25052013
                        Call cls05VT.pRecalculateStockMaster_4SalesAgreement(GetDsValue(pDsDetail, "RefType", I))
                    Case "VEIP"
                        If Trim(GetDsValue(pDsDetail, "RefType", I)).StartsWith("ZWPA:") = False Then
                            Call cls05ZWheels.VHP01_HPVIDT01_UPDATE(GetDsValue(pDsDetail, "RefType", I), "P", GetDsValue(pDsDetail, "VoucherNumber", I), CDate(GetDsValue(pDsHeader, "PaymentDate")), Val(GetDsValue(pDsDetail, "ValueBase", I)), Val(GetDsValue(pDsDetail, "GSTBase", I)), GetDsValue(pDsDetail, "Description", I), "ZA", GetDsValue(pDsDetail, "subcode", I), GetDsValue(pDsDetail, "ItemCode", I), pAction, "APIN", IIf(IsDate(GetDsValue(pDsHeader, "EntryDate")) = False, CDate(GetDsValue(pDsHeader, "PaymentDate")), GetDsValue(pDsHeader, "EntryDate")))
                        End If
                    Case "VEFL"
                        Call cls05ZWheels.VHP01_HPINVT01_RECAL_FLOORINTEREST(GetDsValue(pDsDetail, "RefType", I))
                    Case "VCOE"
                        If Trim(GetDsValue(pDsDetail, "RefType", I)) <> "" Then
                            Call cls05ZWheels.VHP01_HPVIDT01_UPDATE("", "P", GetDsValue(pDsDetail, "VoucherNumber", I), CDate(GetDsValue(pDsHeader, "PaymentDate")), Val(GetDsValue(pDsDetail, "ValueBase", I)), Val(GetDsValue(pDsDetail, "GSTBase", I)), GetDsValue(pDsDetail, "Description", I), "ZA", GetDsValue(pDsDetail, "subcode", I), GetDsValue(pDsDetail, "ItemCode", I), pAction, "APIN", IIf(IsDate(GetDsValue(pDsHeader, "EntryDate")) = False, CDate(GetDsValue(pDsHeader, "PaymentDate")), GetDsValue(pDsHeader, "EntryDate")), GetDsValue(pDsDetail, "RefType", I))
                        End If
                    Case "VEST"
                        If GetDsValue(pDsDetail, "subtype", I).ToUpper = "BRCS" Then
                            Call cls05ZWheels.VHP01_HPVPCOS01_Update(GetDsValue(pDsDetail, "RefType", I), Val(GetDsValue(pDsDetail, "ValueBase", I)), GetDsValue(pDsDetail, "Gst", I), Val(GetDsValue(pDsDetail, "GSTBase", I)), GetDsValue(pDsDetail, "VoucherNumber", I), "", "PAYV", pAction, "ZA", GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsDetail, "Description", I), GetDsValue(pDsHeader, "CustomerCodeAcc"), GetDsValue(pDsHeader, "Cheque"))
                        ElseIf GetDsValue(pDsDetail, "subtype", I).ToUpper = "OTIC" Then
                            Call cls05ZWheels.VHP01_HPVPCOS01_Update(GetDsValue(pDsDetail, "RefType", I), -Val(GetDsValue(pDsDetail, "ValueBase", I)), GetDsValue(pDsDetail, "Gst", I), -Val(GetDsValue(pDsDetail, "GSTBase", I)), GetDsValue(pDsDetail, "VoucherNumber", I), "MISC", "PAYV", pAction, "ZA", GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsDetail, "Description", I), GetDsValue(pDsHeader, "CustomerCodeAcc"), GetDsValue(pDsHeader, "Cheque"))
                        Else
                            If GetDsValue(pDsDetail, "CustCode", I) <> "" And GetDsValue(pDsDetail, "CustName", I) <> "" Then
                                Call cls05ZWheels.VHP01_HPVCOS01_UPDATE(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsDetail, "CustCode", I), GetDsValue(pDsDetail, "CustName", I), GetDsValue(pDsDetail, "VoucherNumber", I), CDate(GetDsValue(pDsHeader, "PaymentDate")), GetDsValue(pDsDetail, "Description", I), "", GetDsValue(pDsDetail, "Comments", I), Val(GetDsValue(pDsDetail, "ValueBase", I)), GetDsValue(pDsDetail, "Gst", I), Val(GetDsValue(pDsDetail, "GSTBase", I)), GetDsValue(pDsHeader, "Cheque"), IIf(IsDate(pDsHeader.Tables(0).Rows(0)!PaymentDate), GetDsValue(pDsHeader, "PaymentDate"), GetDsValue(pDsHeader, "EntryDate")), "ZA", "PAYV", pAction, GetDsValue(pDsDetail, "Code", I), "VEST")
                            Else
                                Call cls05ZWheels.VHP01_HPVCOS01_UPDATE(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsHeader, "CustomerCodeAcc"), GetDsValue(pDsHeader, "PaymentToAcc"), GetDsValue(pDsDetail, "VoucherNumber", I), CDate(GetDsValue(pDsHeader, "PaymentDate")), GetDsValue(pDsDetail, "Description", I), "", GetDsValue(pDsDetail, "Comments", I), Val(GetDsValue(pDsDetail, "ValueBase", I)), GetDsValue(pDsDetail, "Gst", I), Val(GetDsValue(pDsDetail, "GSTBase", I)), GetDsValue(pDsHeader, "Cheque"), IIf(IsDate(pDsHeader.Tables(0).Rows(0)!PaymentDate), GetDsValue(pDsHeader, "PaymentDate"), GetDsValue(pDsHeader, "EntryDate")), "ZA", "PAYV", pAction, GetDsValue(pDsDetail, "Code", I), "VEST")
                            End If
                        End If
                    Case "VECM"
                        If GSPostBrokerCommFromPR = True And GetDsValue(pDsDetail, "ItemCode", I).ToUpper = "BRCOMM" And GetDsValue(pDsDetail, "RefType", I).Trim <> "" And GetDsValue(pDsDetail, "subtype", I).Trim <> "" Then
                            Call cls05VT.pUpdateVSBroker(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "SubType", I), Val(GetDsValue(pDsDetail, "ValueBase", I)))
                        End If
                        ''ItemCode' divided into 2 group, first group - BRCOMM,SALESCOMM and PURCOMM, which will change the 'type' to the first alphabet when update.
                        'second group - FINCOMM, FININCT and INSCOMM - which will change the 'type' to 'P' when update. to prevent conflict because each group will process at different screen.
                        If GetDsValue(pDsDetail, "ItemCode", I) = "BRCOMM" Or GetDsValue(pDsDetail, "ItemCode", I) = "SALESCOM" Or GetDsValue(pDsDetail, "ItemCode", I) = "PURCOM" Then
                            Call cls05ZWheels.VHP01_HPVCMM01_UPDATE(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "subcode", I), GetDsValue(pDsDetail, "SubType", I), Strings.Left(GetDsValue(pDsDetail, "ItemCode", I), 1), Val(GetDsValue(pDsDetail, "ValueBase", I)), Val(GetDsValue(pDsDetail, "ValueBase", I)), CDate(GetDsValue(pDsHeader, "PaymentDate")), GetDsValue(pDsHeader, "Cheque"), "ZA", "PAYV", GetDsValue(pDsHeader, "VoucherNumber"), pAction, GetDsValue(pDsDetail, "ITEMSUBCODE", I), GetDsValue(pDsDetail, "Description", I), Val(GetDsValue(pDsDetail, "RefSQLID", I)), Val(GetDsValue(pDsDetail, "Code", I)))
                            Call cls05ZWheels.VHP01_HPVECM_COMMISSION(GetDsValue(pDsDetail, "RefType", I), "")
                        ElseIf GetDsValue(pDsDetail, "ItemCode", I) = "FINCOMM" Or GetDsValue(pDsDetail, "ItemCode", I) = "FININCT" Or GetDsValue(pDsDetail, "ItemCode", I) = "INSCOMM" Then
                            Dim Type As String = ""
                            If GetDsValue(pDsDetail, "ItemCode", I) = "FINCOMM" Then
                                Type = "FC"
                            ElseIf GetDsValue(pDsDetail, "ItemCode", I) = "FININCT" Then
                                Type = "FI"
                            ElseIf GetDsValue(pDsDetail, "ItemCode", I) = "INSCOMM" Then
                                Type = "IC"
                            End If
                            Call cls05ZWheels.VHP01_HPVCMM01_UPDATE(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "subcode", I), GetDsValue(pDsDetail, "SubType", I), Type, Val(GetDsValue(pDsDetail, "ValueBase", I)), Val(GetDsValue(pDsDetail, "ValueBase", I)), CDate(GetDsValue(pDsHeader, "PaymentDate")), GetDsValue(pDsHeader, "Cheque"), "ZA", "PAYV", GetDsValue(pDsHeader, "VoucherNumber"), pAction, GetDsValue(pDsDetail, "ITEMSUBCODE", I), GetDsValue(pDsDetail, "Description", I), Val(GetDsValue(pDsDetail, "RefSQLID", I)), Val(GetDsValue(pDsDetail, "Code", I)))
                            Call cls05ZWheels.VHP01_HPVECM_COMMISSION(GetDsValue(pDsDetail, "RefType", I), "")
                        Else
                            Call cls05ZWheels.VHP01_HPVCMM01_UPDATE(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "subcode", I), GetDsValue(pDsDetail, "SubType", I), "P", Val(GetDsValue(pDsDetail, "ValueBase", I)), Val(GetDsValue(pDsDetail, "ValueBase", I)), CDate(GetDsValue(pDsHeader, "PaymentDate")), GetDsValue(pDsHeader, "Cheque"), "ZA", "PAYV", GetDsValue(pDsHeader, "VoucherNumber"), pAction, GetDsValue(pDsDetail, "ITEMSUBCODE", I), GetDsValue(pDsDetail, "Description", I), Val(GetDsValue(pDsDetail, "RefSQLID", I)), Val(GetDsValue(pDsDetail, "Code", I)))
                        End If
                        Call cls05VT.VCMM_PAYV(pDsHeader, pDsDetail, I, pAction)

                    Case "FLIN", "FLOT"
                        Call cls05FT.VHP01_HPFLTS01_UPDATE(GetDsValue(pDsDetail, "RefType", I), "P", GetDsValue(pDsDetail, "VoucherNumber", I),
                                CDate(GetDsValue(pDsHeader, "PaymentDate")), GetDsValue(pDsHeader, "CalendarPeriod"), Val(GetDsValue(pDsDetail, "ValueBase", I)), Val(GetDsValue(pDsDetail, "GSTBase", I)),
                                GetDsValue(pDsHeader, "Cheque"), CDate(GetDsValue(pDsHeader, "ChequeDate")), Left(GetDsValue(pDsDetail, "Description", I), 500),
                                "ZA", pAction, "PAYV", IIf(IsDate(GetDsValue(pDsHeader, "EntryDate")) = False, CDate(GetDsValue(pDsHeader, "PaymentDate")),
                                GetDsValue(pDsHeader, "EntryDate")), GetDsValue(pDsDetail, "subcode", I) & "", GetDsValue(pDsDetail, "ItemCode", I) & "",
                                GetDsValue(pDsDetail, "ITEMSUBCODE", I) & "", GetDsValue(pDsHeader, "CustomerCodeAcc"), GetDsValue(pDsHeader, "PaymentToAcc"),
                                GetDsValue(pDsDetail, "Ext"), GetDsValue(pDsDetail, "RefDoc", I), GetDsValue(pDsDetail, "FlrTransDateFrom", I), GetDsValue(pDsDetail, "FlrTransDateTo", I))
                        Call cls05FT.HPFLOT01_UPDATE(pAction, pDsHeader, pDsDetail, I, "PAYV")
                        If GSINcludeFloorInCostToVest AndAlso cls05FT.pGetIncludeToVEST(GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsDetail, "SubCode", I), GetDsValue(pDsDetail, "ItemSubCode", I)) Then
                            If GetDsValue(pDsDetail, "ITEMSUBCODE", I) = "FLIN-OTHER-COST" Then
                                Call cls05FT.VHP01_HPVCOS81_UPDATE(pAction, pDsHeader, pDsDetail, I, "PAYV")
                            End If
                        End If
                        If GetDsValue(pDsDetail, "SUBCODE", I) = "FLOT" Then Call cls05FT.pRecalculateFlOT_By_SubClass(GetDsValue(pDsDetail, "RefType", I))
                        If GetDsValue(pDsDetail, "SUBCODE", I) = "FLIN" Then Call cls05FT.pRecalculateFlIN_By_SubClass(GetDsValue(pDsDetail, "RefType", I))
                        If GetDsValue(pDsDetail, "SUBCODE", I) = "FLIN" Then Call cls05FT.FLIN_EXT(GetDsValue(pDsDetail, "RefType", I))
                        If GetDsValue(pDsDetail, "SUBCODE", I) = "FLIN" Then Call cls05VT.UpdateFloorStockDate(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "FlrTransDateFrom", I), GetDsValue(pDsDetail, "FlrTransDateTo", I)) '[jiancheng] 20130403 ST201304-016
                        If GetDsValue(pDsDetail, "SUBCODE", I) = "FLIN" Then Call cls05FT.UpdateFloorStockInterest(GetDsValue(pDsDetail, "RefType", I)) '[jiancheng] 20130409 ST201304-061
                    Case "MIIN"
                        Call cls05MI.VHP01_HPDORP01_UPDATE(GetDsValue(pDsHeader, "Cheque"), GetDsValue(pDsHeader, "ChequeDate"), GetDsValue(pDsHeader, "CalendarPeriod"), Val(GetDsValue(pDsDetail, "AppliedBase", I)), "MIIN", GetDsValue(pDsDetail, "CostCode", I), GetDsValue(pDsHeader, "PaymentTo"), GetDsValue(pDsDetail, "ItemCode", I), vpStaffId, "ZA", "PAYV", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsDetail, "RefType", I), "", "P", pAction)
                    Case "MIPR"
                        Call cls05MI.VHP01_HPPRRP01_UPDATE(GetDsValue(pDsHeader, "Cheque"), GetDsValue(pDsHeader, "ChequeDate"), GetDsValue(pDsHeader, "CalendarPeriod"), Val(GetDsValue(pDsDetail, "AppliedBase", I)), "MIPR", GetDsValue(pDsDetail, "CostCode", I), GetDsValue(pDsHeader, "PaymentTo"), GetDsValue(pDsDetail, "ItemCode", I), vpStaffId, "ZA", "PAYV", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsDetail, "RefType", I), "", "P", pAction)
                    Case "MISL"
                        Call cls05MI.MISL(pDsHeader, pDsDetail, I, "PAYV")

                    Case "MIEX"
                        cls05MI.MIEX(pDsDetail, I)

                    Case "HPFI"
                        Call cls05BD.VHP01_HPBTRN01_UPDATE(GetDsValue(pDsHeader, "Cheque"), GetDsValue(pDsHeader, "chequedate") _
                            , GetDsValue(pDsDetail, "code", I), GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsHeader, "PaymentType"),
                            GetDsValue(pDsDetail, "VoucherNumber", I), pAction, GetDsValue(pDsDetail, "Due_Dt", I),
                            Val(GetDsValue(pDsDetail, "insnumb", I)), Val(GetDsValue(pDsDetail, "InsPaid", I)), Val(GetDsValue(pDsDetail, "Lte_Pd", I)),
                            Val(GetDsValue(pDsDetail, "InstAmt", I)), Val(GetDsValue(pDsDetail, "Balance", I)), Val(GetDsValue(pDsDetail, "AppliedBase", I)),
                            Val(GetDsValue(pDsDetail, "fla_ppd", I)), Val(GetDsValue(pDsDetail, "fla_ipd", I)), Val(GetDsValue(pDsDetail, "r78_ppd", I)),
                            Val(GetDsValue(pDsDetail, "r78_ipd", I)), GetDsValue(pDsDetail, "CostCode", I), Val(GetDsValue(pDsDetail, "Over_short", I)),
                            Val(GetDsValue(pDsDetail, "Rebate", I)), Val(GetDsValue(pDsDetail, "InsFrom", I)), Val(GetDsValue(pDsDetail, "InsTo", I)), GetDsValue(pDsDetail, "subcode", I),
                            GetDsValue(pDsDetail, "code", I), "PAYV", GetDsValue(pDsHeader, "paymentdate"), GetDsValue(pDsDetail, "staffid", I), GetDsValue(pDsDetail, "entrydate", I), GetDsValue(pDsDetail, "lastaddeditstaff", I), GetDsValue(pDsDetail, "lastaddedit", I))

                        Call cls05BD.vhp01_HPBLOK01_Close(GetDsValue(pDsDetail, "subcode", I), GetDsValue(pDsDetail, "RefType", I), "C",
                            GetDsValue(pDsHeader, "PaymentDate"), Val(GetDsValue(pDsDetail, "InstAmt", I)), 0,
                            pAction, GetDsValue(pDsDetail, "VoucherNumber", I), "", GetDsValue(pDsHeader, "PaymentDate"))

                        Call cls21Hire.m21CostType_ARIN(pDsHeader, pDsDetail, pAction, I, "ZWBD", "APIN")
                    Case "HPFS"
                        Call cls05BD.VHP01_HPBTRN01_UPDATE(GetDsValue(pDsHeader, "Cheque"), GetDsValue(pDsHeader, "chequedate") _
                            , GetDsValue(pDsDetail, "code", I), GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsHeader, "PaymentType"),
                            GetDsValue(pDsDetail, "VoucherNumber", I), pAction, GetDsValue(pDsDetail, "Due_Dt", I),
                            Val(GetDsValue(pDsDetail, "insnumb", I)), Val(GetDsValue(pDsDetail, "InsPaid", I)), Val(GetDsValue(pDsDetail, "Lte_Pd", I)),
                            Val(GetDsValue(pDsDetail, "InstAmt", I)), Val(GetDsValue(pDsDetail, "Balance", I)), Val(GetDsValue(pDsDetail, "AppliedBase", I)),
                            Val(GetDsValue(pDsDetail, "fla_ppd", I)), Val(GetDsValue(pDsDetail, "fla_ipd", I)), Val(GetDsValue(pDsDetail, "r78_ppd", I)),
                            Val(GetDsValue(pDsDetail, "r78_ipd", I)), GetDsValue(pDsDetail, "CostCode", I), Val(GetDsValue(pDsDetail, "Over_short", I)),
                            Val(GetDsValue(pDsDetail, "Rebate", I)), Val(GetDsValue(pDsDetail, "InsFrom", I)), Val(GetDsValue(pDsDetail, "InsTo", I)), GetDsValue(pDsDetail, "subcode", I),
                            GetDsValue(pDsDetail, "code", I), "PAYV", GetDsValue(pDsHeader, "paymentdate"), GetDsValue(pDsDetail, "staffid", I), GetDsValue(pDsDetail, "entrydate", I), GetDsValue(pDsDetail, "lastaddeditstaff", I), GetDsValue(pDsDetail, "lastaddedit", I))

                        Call cls05BD.vhp01_HPBLOK01_Close(GetDsValue(pDsDetail, "subcode", I), GetDsValue(pDsDetail, "RefType", I), "C",
                            GetDsValue(pDsHeader, "PaymentDate"), Val(GetDsValue(pDsDetail, "InstAmt", I)),
                            (-1 * Val(GetDsValue(pDsDetail, "Rebate_mth", I))), pAction, GetDsValue(pDsDetail, "VoucherNumber", I), GetDsValue(pDsDetail, "CostCode", I),
                            GetDsValue(pDsHeader, "PaymentDate"))

                        Call cls21Hire.m21CostType_ARIN(pDsHeader, pDsDetail, pAction, I, "ZWBD", "APIN")
                    Case "HPCS"
                        Call cls05HP.VHP01_ZWAddCharges_Update("HPHI", GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "CostCode", I),
                            GetDsValue(pDsHeader, "PaymentDate"), GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsDetail, "ItemCode", I) & "",
                            (-1 * Val(GetDsValue(pDsDetail, "ValueBase", I))), GetDsValue(pDsDetail, "Description", I), "ZA", "PAYV", GetDsValue(pDsDetail, "code", I),
                            pAction, "CONVERT(SMALLDATETIME, '" & Now.Date & "', 103)", vpStaffId, GetDsValue(pDsDetail, "Rev_No", I), IIf(vppPayvUpdateAddchargeTrnsType = "" Or vppPayvUpdateAddchargeTrnsType = "COST", "COST", "SUPP"))
                    Case "RICS"
                        Call cls21Hire.m21CostType_UpdateReverse("PAYV", GetDsValue(pDsHeader, "VoucherNumber"), Val(GetDsValue(pDsDetail, "Code", I)),
                                        GetDsValue(pDsDetail, "LedgerCode", I), GetDsValue(pDsHeader, "ContactType"), GetDsValue(pDsHeader, "CustomerCode"),
                                        GetDsValue(pDsHeader, "PaymentTo"), GetDsValue(pDsHeader, "Cheque"), GetDsValue(pDsHeader, "PaymentDate"),
                                        GetDsValue(pDsHeader, "CalendarPeriod"), GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsDetail, "RefType", I),
                                        GetDsValue(pDsDetail, "CostCode", I), Val(GetDsValue(pDsDetail, "ValueBase", I)), GetDsValue(pDsDetail, "Description", I),
                                        GetDsValue(pDsDetail, "Comments", I), GetDsValue(pDsDetail, "Comments", I), pAction)
                    Case "RIDP"
                        Call cls21Hire.RIDP_Deposit(pDsHeader, pDsDetail, I)
                    Case "RIPC"
                        Call cls21Hire.m21PurchaseCostRentalItem_APIN(pDsHeader, pDsDetail, pAction, I, "PAYV")
                        Call cls21Hire.m21PurchaseCostAssetAccountInfo_APIN(pDsHeader, pDsDetail, pAction, I, "PAYV")
                    Case "RMTF"
                        Select Case pAction
                            Case "U"
                                Call cls21Hire.AddMemberTransaction(Val(GetDsValue(pDsDetail, "code", I)), "PAYV", Val(GetDsValue(pDsDetail, "ValueBase", I)), GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "CostCode", I), GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsHeader, "Cheque"), GetDsValue(pDsHeader, "VoucherNumber"))
                            Case "R"
                                cls00Connection.UpdateData("delete from m21MemberTrans where RefSQLID=" & Val(GetDsValue(pDsDetail, "code", I)))
                        End Select
                    Case "CONT"
                        Call cls03ContraMaster.ContraModule_Update(pDsHeader, pDsDetail, I, pAction, "PAYV")
                    Case "HPAV"
                        Try
                            Call cls00Common.SetScreenType(cls00Common.pGetFiledValue("HPMast01", "ScreenType", "HP_AC", GetDsValue(pDsDetail, "RefType", I), vpConnStrZW))

                            If GetDsValue(pDsHeader, "Cheque").EndsWith("-R") Then
                                Call HPAV_UPDATE(pAction, GetDsValue(pDsDetail, "VoucherNumber", I), GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "COSTCODE", I), GetDsValue(pDsDetail, "LedgerCode", I), GetDsValue(pDsDetail, "SubLedgerCode", I), GetDsValue(pDsDetail, "LedgerName", I), GetDsValue(pDsDetail, "Gst", I), GetDsValue(pDsDetail, "Currency", I), Val(GetDsValue(pDsDetail, "UnitOriginal", I)), GetDsValue(pDsDetail, "Description", I), GetDsValue(pDsDetail, "CODE", I), True)
                            Else
                                Call HPAV_UPDATE(pAction, GetDsValue(pDsDetail, "VoucherNumber", I), GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "COSTCODE", I), GetDsValue(pDsDetail, "LedgerCode", I), GetDsValue(pDsDetail, "SubLedgerCode", I), GetDsValue(pDsDetail, "LedgerName", I), GetDsValue(pDsDetail, "Gst", I), GetDsValue(pDsDetail, "Currency", I), Val(GetDsValue(pDsDetail, "UnitOriginal", I)), GetDsValue(pDsDetail, "Description", I), GetDsValue(pDsDetail, "CODE", I), False)
                            End If
                        Catch ex As Exception
                            Throw ex
                        Finally
                            Call cls00Common.ResetScreenType()
                        End Try
                    Case "BDLN"
                        Call cls05HP.VHP01_HPLNREL01_UPDATE(pAction, GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "SUBCODE", I), "PAYV", GetDsValue(pDsDetail, "subtype", I), GetDsValue(pDsDetail, "VoucherNumber", I), CDate(GetDsValue(pDsHeader, "PaymentDate")), Val(GetDsValue(pDsDetail, "ValueBase", I)),
                                                            GetDsValue(pDsDetail, "GST", I), Val(GetDsValue(pDsDetail, "GSTRATE", I)), Val(GetDsValue(pDsDetail, "GstBase", I)), Val(GetDsValue(pDsDetail, "AppliedBase", I)), GetDsValue(pDsDetail, "Description", I), GetDsValue(pDsDetail, "ItemCode", I))
                    Case "DEPO"
                        If Val(GetDsValue(pDsDetail, "AppliedBase", I)) >= 0 And Val(GetDsValue(pDsDetail, "AppliedOriginal", I)) >= 0 Then
                            Call cls02Deposit.m02DepositTrans_DEPO_Update(pAction, GetDsValue(pDsDetail, "RefType", I), "PAYV", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "PaymentDate"), GetDsValue(pDsDetail, "Description", I), 0, 0, Val(GetDsValue(pDsDetail, "AppliedBase", I)), Val(GetDsValue(pDsDetail, "AppliedOriginal", I)), GetDsValue(pDsDetail, "Currency", I), Val(GetDsValue(pDsDetail, "Code", I)))
                        Else
                            Call cls02Deposit.m02DepositTrans_DEPO_Update(pAction, GetDsValue(pDsDetail, "RefType", I), "PAYV", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "PaymentDate"), GetDsValue(pDsDetail, "Description", I), -1 * Val(GetDsValue(pDsDetail, "AppliedBase", I)), -1 * Val(GetDsValue(pDsDetail, "AppliedOriginal", I)), 0, 0, GetDsValue(pDsDetail, "Currency", I), Val(GetDsValue(pDsDetail, "Code", I)))
                        End If

                        Call cls02Deposit.PaymentAutoGenInvoice(pAction, GetDsValue(pDsHeader, "VoucherNumber"), CDate(GetDsValue(pDsHeader, "PaymentDate")), GetDsValue(pDsHeader, "ContactTypeAcc"), GetDsValue(pDsHeader, "CustomerCodeAcc"),
                                                   GetDsValue(pDsHeader, "CalendarPeriod"), Val(GetDsValue(pDsHeader, "CODE")), GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "LedgerCode", I), GetDsValue(pDsDetail, "SubLedgerCode", I),
                                                   GetDsValue(pDsDetail, "Currency", I), Val(GetDsValue(pDsDetail, "ExchangeRate", I)), Val(GetDsValue(pDsDetail, "UnitOriginal", I)), Val(GetDsValue(pDsDetail, "UnitBase", I)),
                                                   GetDsValue(pDsDetail, "Gst", I), Val(GetDsValue(pDsDetail, "GstRate", I)), Val(GetDsValue(pDsDetail, "GstOriginal", I)), Val(GetDsValue(pDsDetail, "GstBase", I)), DBNull2False(GetDsValue(pDsDetail, "IsAdvancedPayment", I)))

                    Case "PPMT"
                        Select Case pAction.ToUpper
                            Case "U"
                                Call cls02Prepayment.PrePaymentTrans_Insert(GetDsValue(pDsDetail, "ItemCode", I), "PAYV", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "PaymentDate"), Val(GetDsValue(pDsDetail, "ValueBase", I)), 0, 0, GetDsValue(pDsDetail, "Description", I))
                                Call cls02Prepayment.PrePayment_CalBalance(GetDsValue(pDsDetail, "ItemCode", I))
                                Call cls02Prepayment.Prepayment_UpdatePTStatus(GetDsValue(pDsDetail, "ItemCode", I))
                            Case "R"
                                cls00Connection.UpdateData("delete from  m02PrepaymentTrans where PrePaymentID=N'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "ItemCode", I)) & "' and DocType='PAYV' and DocRef=N'" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "VoucherNumber")) & "' ")
                                Call cls02Prepayment.PrePayment_CalBalance(GetDsValue(pDsDetail, "ItemCode", I))
                                Call cls02Prepayment.Prepayment_UpdatePTStatus(GetDsValue(pDsDetail, "ItemCode", I))
                        End Select
                    Case "HPOP"
                        Dim Ds_Recv = cls00Connection.getDataSet("select sum(b.AppliedBase) as SumRecv from m02Recv A Inner join m02RecvDet B on a.VoucherNumber=b.VoucherNumber
                                                                    where b.SubCode='HPOP' and a.PostStatus='P' AND b.RefType='" & GetDsValue(pDsDetail, "RefType", I) & "'")
                        Dim Ds_Payv = cls00Connection.getDataSet("select sum(b.AppliedBase) as SumPayv from m02Payv A Inner join m02PayvDet B on a.VoucherNumber=b.VoucherNumber
                                                                    where b.SubCode='HPOP' and a.PostStatus='P' AND b.RefType='" & GetDsValue(pDsDetail, "RefType", I) & "'")
                        Dim SumRecv As Decimal = IIf(RowCount(Ds_Recv) > 0, Format2Value(GetDsValue(Ds_Recv, "SumRecv")), 0)
                        Dim SumPayv As Decimal = IIf(RowCount(Ds_Payv) > 0, Format2Value(GetDsValue(Ds_Payv, "SumPayv")), 0)
                        Dim updateHPMasterOverpaidSql = "Update HPMAST01 set Overpaid = " & SumRecv - SumPayv & " where hp_ac='" & GetDsValue(pDsDetail, "RefType", I) & "'"
                        cls00Connection.UpdateDataZW(updateHPMasterOverpaidSql)
                End Select
            End With
        Catch ex As Exception
            cls07Maintain.ErrorLog_Insert("PAYV", 0, ex.Message, "Update_PAYV", GetDsValue(pDsDetail, "RefType", I))
            Throw ex
        End Try
    End Sub

    Public Sub pCalAPnHPCMComm(ByVal SubCode As String, ByVal RefType As String, ByVal pDsHeader As DataSet, ByVal pDsDetail As DataSet, ByVal I As Integer, ByVal pDsPayable As DataSet, ByVal pAction As String, Optional ByVal pModule As String = "")
        Try
            Dim ItemCode As String = "", SubClass As String = ""
            If SubCode = "HPAA" Then
                ItemCode = "HPADN-COM"
                SubClass = "HPCM-HPADMIN-COM"
            ElseIf SubCode = "HPAF" Then
                ItemCode = "HPFIN-COMM"
                SubClass = "HPCM-HPFINANCE-COM"
            ElseIf SubCode = "HPAL" Then
                ItemCode = "HPLOAN-COM"
                SubClass = "HPCM-HPLOAN-COM"
            End If

            Dim ValueBase, GSTRATE, GstBase, AppliedBase As Decimal
            Dim Gst As String

            GSTRATE = GetDsValue(pDsPayable, "GSTRATE")
            Gst = GetDsValue(pDsPayable, "Gst")


            If pModule.ToUpper = "JRNV" Then
                AppliedBase = Val(GetDsValue(pDsDetail, "DebitBase", I)) - Val(GetDsValue(pDsDetail, "CreditBase", I))
                GstBase = 0
                ValueBase = Val(GetDsValue(pDsDetail, "DebitBase", I)) - Val(GetDsValue(pDsDetail, "CreditBase", I))
            Else
                AppliedBase = Val(GetDsValue(pDsDetail, "AppliedBase", I))
                GstBase = Val(GetDsValue(pDsDetail, "GstBase", I))
                ValueBase = Val(GetDsValue(pDsDetail, "ValueBase", I))
            End If

            If GSTRATE <> 0 Then
                ValueBase = (AppliedBase / (1 + (GSTRATE / 100)))
                GstBase = AppliedBase - ValueBase
            End If

            Dim vDetSUBCODE As String = ""
            Dim docDate As Date = Today
            If pModule = "JRNV" Then
                vDetSUBCODE = GetDsValue(pDsDetail, "SUB", I)
                If IsDate(GetDsValue(pDsHeader, "JournalDate")) Then docDate = GetDsValue(pDsHeader, "JournalDate")
            Else
                vDetSUBCODE = GetDsValue(pDsDetail, "SUBCODE", I)
                If IsDate(GetDsValue(pDsHeader, "PaymentDate")) Then docDate = GetDsValue(pDsHeader, "PaymentDate")
            End If

            If pModule.Trim = "" Then pModule = "PAYV"

            Call cls05HP.VHP01_HPLNREL01_UPDATE(pAction, GetDsValue(pDsPayable, "RefType"), vDetSUBCODE, pModule, GetDsValue(pDsPayable, "HdrCustCode"), GetDsValue(pDsDetail, "VoucherNumber", I), docDate, ValueBase,
                              Gst, GSTRATE, GstBase, AppliedBase, GetDsValue(pDsDetail, "Description", I), SubClass)

            'Call cls05HP.VHP01_HPLNREL01_UPDATE(pAction, GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "SUBCODE", I), "APIN", GetDsValue(pDsDetail, "HdrCustCode", I), GetDsValue(pDsDetail, "VoucherNumber", I), CDate(GetDsValue(pDsDetail, "SalesDate")), Val(GetDsValue(pDsDetail, "ValueBase", I)), _
            '                                               GetDsValue(pDsDetail, "GST", I), Val(GetDsValue(pDsDetail, "GSTRATE", I)), Val(GetDsValue(pDsDetail, "GstBase", I)), Val(GetDsValue(pDsDetail, "AppliedBase", I)), GetDsValue(pDsDetail, "Description", I), SubClass)

            Call pCalnUpdateComm(ItemCode, RefType)

        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub pCalnUpdateComm(ByVal ItemCode As String, ByVal RefType As String)
        Dim field As String = "", SubClass As String = ""
        Select Case ItemCode
            Case "HPADN-COM"
                field = "AdminComPaid"
                SubClass = "HPCM-HPADMIN-COM"
            Case "HPFIN-COMM"
                field = "FinanceComPaid"
                SubClass = "HPCM-HPFINANCE-COM"
            Case "HPLOAN-COM"
                field = "LoanComPaid"
                SubClass = "HPCM-HPLOAN-COM"
        End Select
        If field <> "" Then
            Dim FinanceComPaid As Decimal = 0
            Dim dsComPaid As New DataSet
            dsComPaid = cls00Connection.getDataSetZW("SELECT sum(isnull(VALUE,0)) as  FinanceComPaid FROM HPLNREL01 where HP_AC=N'" & cls00Regional.String_Filter(RefType) & "' and SubClass='" & cls00Regional.String_Filter(SubClass) & "' ")
            If RowCount(dsComPaid) > 0 Then
                FinanceComPaid = Val(GetDsValue(dsComPaid, "FinanceComPaid"))
            End If
            dsComPaid.Dispose()

            cls00Connection.UpdateDataZW("update hpmast01 set " & field & "=" & FinanceComPaid & " where HP_AC='" & cls00Regional.String_Filter(RefType) & "'")

        End If
    End Sub

    Public Sub pCalnUpdateCommBasedOnSubClass(ByVal SubClass As String, ByVal RefType As String)
        Dim field As String = ""
        Select Case SubClass
            Case "HPCM-HPADMIN-COM"
                field = "AdminComPaid"
            Case "HPCM-HPFINANCE-COM"
                field = "FinanceComPaid"
            Case "HPCM-HPLOAN-COM"
                field = "LoanComPaid"
            Case "HPCM-HPSALES-COM"
                field = "SlsmanCommPaid"
            Case "HPCM-HPDEL-COM"
                field = "DelCommPaid"
        End Select
        If field <> "" Then
            Dim Amount As Decimal = 0
            Dim dsComPaid As New DataSet
            dsComPaid = cls00Connection.getDataSetZW("SELECT sum(isnull(VALUE,0)) as Amount FROM HPLNREL01 where HP_AC=N'" & cls00Regional.String_Filter(RefType) & "' and SubClass='" & cls00Regional.String_Filter(SubClass) & "' ")
            If RowCount(dsComPaid) > 0 Then
                Amount = Val(GetDsValue(dsComPaid, "Amount"))
            End If
            dsComPaid.Dispose()

            If field = "SlsmanCommPaid" Or field = "DelCommPaid" Then
                cls00Connection.UpdateDataZW("update HPMast_Ex01 set " & field & "=" & Amount & " where HP_AC='" & cls00Regional.String_Filter(RefType) & "'")
            Else
                cls00Connection.UpdateDataZW("update hpmast01 set " & field & "=" & Amount & " where HP_AC='" & cls00Regional.String_Filter(RefType) & "'")
            End If
        End If
    End Sub

    'finish
    Public Function InitSqlCode(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", vpConnStr) = False Then
                Throw New Exception("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ") VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    'finish
    ' Use a function to control the LedgerGroup Selection and can be share by other calling function
    Public Sub m02payvDet_SelectLedgerGroup(ByRef pGroupID As String, ByRef pGrpDetID As String,
        ByRef pGrpDetStr As String, ByVal pLedgerCode As String, ByVal pSubLedgerCode As String)
        Try
            If vpMod0226 = True And cls02GL.COAGroupExist(pLedgerCode, pSubLedgerCode) = True Then
                ' Reset variables
                pGroupID = ""
                pGrpDetID = ""
                pGrpDetStr = ""

                ' Prompt COA Group Selection screen 
                vpSearchItem1 = pLedgerCode
                vpSearchItem2 = pSubLedgerCode

                Dim f02COAGroupSel As New f02COAGroupSel
                f02COAGroupSel.ShowDialog()

                pGroupID = cls00Regional.Nothing_toString(f02COAGroupSel.vGroupID)
                pGrpDetStr = pGrpDetStr & cls00Regional.Nothing_toString(f02COAGroupSel.vGroupName)

                f02COAGroupSel.Close()
                f02COAGroupSel.Dispose()

                ' Group ID empty means user cancel selection for Group & There's records in GroupDetail for selection
                If pGroupID <> "" Then
                    ' Prompt COA Group Detail selection screen
                    Call cls00Regional.ClearAllSearchItems()

                    vpSearchItem1 = pLedgerCode
                    vpSearchItem2 = pSubLedgerCode
                    vpSearchItem3 = pGroupID

                    Dim f02COAGroupDetSel As New f02COAGroupDetSel
                    f02COAGroupDetSel.ShowDialog()

                    pGrpDetID = cls00Regional.Nothing_toString(f02COAGroupDetSel.vDetailID)

                    ' Detail ID empty means user cancel selection for Detail
                    If pGrpDetID <> "" Then
                        pGrpDetStr = pGrpDetStr & " - " & cls00Regional.Nothing_toString(f02COAGroupDetSel.vDetailName)
                    Else
                        pGroupID = ""
                        pGrpDetStr = ""
                    End If

                    f02COAGroupDetSel.Close()
                    f02COAGroupDetSel.Dispose()
                Else
                    pGrpDetID = ""
                    pGrpDetStr = ""
                End If
            Else
                ' Clear Value if not gone thru COA Group Selection
                pGroupID = ""
                pGrpDetID = ""
                pGrpDetStr = ""
            End If
        Catch ex As Exception
            MsgBox("<z02Payv.m02PayvDet_SelectLedgerGroup> " & ex.Message)
        End Try
    End Sub
    'finish
    Public Sub Print_Payv(ByVal pVouchernumber As String)
        Try
            Dim vDs02PayvDet As New DataSet, vVoucherNumber As String, vHaveDist As Boolean, strReport As String, vStatus As String
            Dim vDs02Payv As New DataSet
            vVoucherNumber = pVouchernumber
            vDs02Payv = cls00Connection.getDataSet("select * from m02payv WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "' ")
            If RowCount(vDs02Payv) <= 0 Then Exit Sub
            vDs02PayvDet = cls00Connection.getDataSet("SELECT * FROM m02PayvDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "' ", vpConnStr)
            If RowCount(vDs02PayvDet) > 0 Then
                vHaveDist = True
            Else
                vHaveDist = False
            End If

            If vHaveDist Then
                strReport = "\02PAYV00.RPT"
            Else
                strReport = "\02PAYV001.RPT"
            End If

            Call cls00Common.Report_Init(vpReportDocument, strReport)

            vStatus = ""
            If GetDsValue(vDs02Payv, "PostStatus") = "V" Then
                vStatus = "V O I D !"
            Else
                If Val(GetDsValue(vDs02Payv, "BaseAmount")) <> Val(GetDsValue(vDs02Payv, "AppliedBase")) Then
                    vStatus = "O U T  O F  B A L A N C E !"
                End If
            End If
            vpReportDocument.SetParameterValue("pStatus", vStatus)
            vpReportDocument.SetParameterValue("pCompanyRoc", vppCompanyRoc)
            vpReportDocument.SetParameterValue("pVoucherNumber", vVoucherNumber)
            '  vpReportDocument.SetParameterValue("pGstRegNos", vppGstRegNos)
            '  vpReportDocument.SetParameterValue("pCompanyName", vppCompanyName)
            '  vpReportDocument.SetParameterValue("pCompanyAddress", vppCompanyAddress)
            '   vpReportDocument.SetParameterValue("pCompanyTel", "Tel: " & vppCompanyTel & " Fax: " & vppCompanyFax)
            vpReportDocument.SetParameterValue("pCurrBase", vppCurrBase)


            If vppPathImageStaffSgn.Trim <> "" And GetDsValue(vDs02Payv, "StaffID").Trim <> "" Then
                Dim path As String = vppPathImageStaffSgn
                If path.EndsWith("\") = False Then path = path & "\"
                path = path & GetDsValue(vDs02Payv, "StaffID") & "-A.jpg"
                If System.IO.File.Exists(path) Then
                    Dim conn As SqlConnection = New SqlConnection(vpConnStr)
                    conn.Open()
                    Dim cmd As SqlCommand = conn.CreateCommand
                    Dim sqlStr As String = "update m03Staff set Singature=@Singature where StaffID='" & cls00Regional.String_Filter(GetDsValue(vDs02Payv, "StaffID")) & "'"
                    cmd.CommandText = sqlStr
                    Dim pctImage As New System.Windows.Forms.PictureBox
                    pctImage.Image = Image.FromFile(path)
                    Dim mstr As New MemoryStream
                    pctImage.Image.Save(mstr, pctImage.Image.RawFormat)
                    Dim pArrImage As Byte() = mstr.GetBuffer()
                    cmd.Parameters.Add(New SqlParameter("@Singature", SqlDbType.Image)).Value = pArrImage
                    cmd.ExecuteNonQuery()
                End If
            End If

            'Select Case vppRptPayvSize
            '    Case "A5" : crxReport.PaperSize = crPaperA5 : crxReport.PaperOrientation = crLandscape
            '    Case "A4" : crxReport.PaperSize = crPaperA4 : crxReport.PaperOrientation = crPortrait
            '    Case Else : crxReport.PaperSize = crPaperUser : crxReport.PaperOrientation = crDefaultPaperOrientation
            'End Select

            ' Initialize Table Logon Info for crystal report
            vDs02Payv.Clear() : vDs02Payv.Dispose()
            vDs02PayvDet.Clear() : vDs02Payv.Dispose()

            If vppRptPayvSize <> "" Then
                Dim oPS As New Drawing.Printing.PrinterSettings
                Dim docToPrint As New Drawing.Printing.PrintDocument
                docToPrint.PrinterSettings.PrinterName = oPS.PrinterName
                Dim rawKind As Integer
                For i = 0 To docToPrint.PrinterSettings.PaperSizes.Count - 1
                    If docToPrint.PrinterSettings.PaperSizes(i).PaperName.ToUpper = vppRptPayvSize.ToUpper Then
                        'rawKind = CInt(docToPrint.PrinterSettings.PaperSizes(i).GetType().GetField("kind", Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic).GetValue(docToPrint.PrinterSettings.PaperSizes(i)))
                        'vpReportDocument.PrintOptions.PaperSize = CType(rawKind, CrystalDecisions.Shared.PaperSize)
                        vpReportDocument.PrintOptions.PaperSize = docToPrint.PrinterSettings.PaperSizes(i).RawKind
                        Exit For
                    End If
                Next
            End If

            If vppRptPAYVPreview = "N" Then
                vpReportDocument.PrintToPrinter(1, False, 0, 0)
                MsgBox("Print Successful")
            Else
                If vppRptPayvSize <> "" Then
                    Dim F00REPORT As New F00REPORT
                    F00REPORT.crvReport.ReportSource = vpReportDocument
                    For Each control In F00REPORT.crvReport.Controls
                        If TypeOf control Is System.Windows.Forms.ToolStrip Then
                            Dim tsNewItem As ToolStripItem = DirectCast(control, ToolStrip).Items.Add("")
                            tsNewItem.ToolTipText = "Print"
                            Dim img As Image = My.Resources.printer_32
                            tsNewItem.Image = img
                            DirectCast(control, ToolStrip).Items.Insert(1, tsNewItem)
                            AddHandler tsNewItem.Click, AddressOf pReportNewItem_Click
                        End If
                    Next
                    F00REPORT.crvReport.ShowPrintButton = False
                    F00REPORT.Text = F00REPORT.Text & " PAYVMENT VOUCHERNUMBER "
                    F00REPORT.ShowDialog()
                Else
                    Dim F00REPORT As New F00REPORT
                    F00REPORT.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source
                    F00REPORT.Text = F00REPORT.Text & " PAYVMENT VOUCHERNUMBER "
                    F00REPORT.ShowDialog() ' Print report in Crystal Report Viewer
                    vpReportDocument.Close()
                End If
            End If
            'Dim Printing As New F00REPORT
            'Printing.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source
            'Printing.ShowDialog() ' Print report in Crystal Report Viewer
            'Printing.Text = Printing.Text & " PAYVMENT VOUCHERNUMBER "
            'vpReportDocument.Close()
        Catch ex As Exception
            MsgBox("<f02Payv.btnPrint_Click> " & ex.Message)
        End Try
    End Sub


    Public Sub HPAV_UPDATE(ByVal vAction As String, ByVal VOUCHER_NO As String, ByVal HP_AC As String, ByVal REG_NO As String, ByVal LEDGER_CODE As String, ByVal SUB_LEDGER_CODE As String, ByVal LEDGER_NAME As String, ByVal GST_TYPE As String, ByVal CURRENCY As String, ByVal UNIT_ORIGINAL As Decimal, ByVal DESCRIPTION As String, ByVal DET_CODE As String, ByVal IsReturn As Boolean)
        If vAction = "R" Then

        Else
            Dim dsTmp As DataSet = cls00Connection.getDataSet("select * from m02RecvDet where MainRefCode='" & DET_CODE & "'")
            If RowCount(dsTmp) > 0 Then
                Exit Sub
            End If

            Dim BankID As String = ""
            Dim PaymentType As String = ""
            Dim ChequeRef As String = ""
            Dim Finance As String = ""
            Dim FirstDueDate As Date = Now
            Dim VoucherNumber As String = ""
            Dim Period As String = ""
            Dim strSql As String

            vpSearchItem1 = HP_AC
            vpSearchItem2 = REG_NO

            Dim f02HPAVUpdate As New f02HPAVUpdate
            f02HPAVUpdate.ShowDialog()
            If vpError = False Then
                BankID = vpSearchItem3
                PaymentType = vpSearchItem4
                ChequeRef = vpSearchItem5

                Dim vDsHPBlock As DataSet = cls00Connection.getDataSetZW("select * from hpmast01 where hp_ac='" & cls00Regional.String_Filter(HP_AC) & "' ")
                If RowCount(vDsHPBlock) <= 0 Then Exit Sub
                Finance = GetDsValue(vDsHPBlock, "Finance")
                FirstDueDate = CDate(GetDsValue(vDsHPBlock, "Due_1st"))
                Period = cls00Regional.Period_Calendar(FirstDueDate)

                Dim vDsContactMaster As DataSet = cls00Connection.getDataSet("SELECT * FROM m03ContactMaster where ContID='" & cls00Regional.String_Filter(Finance) & "'")
                If RowCount(vDsContactMaster) <= 0 Then
                    Dim ContactID = cls00Common.pGetFiledValue("HPBANK88", "ContactID", "Code", Finance, vpConnStrZW88)
                    vDsContactMaster.Clear()
                    vDsContactMaster = cls00Connection.getDataSet("SELECT * FROM m03ContactMaster where isnull(ContID, '')<>'' and ContID='" & cls00Regional.String_Filter(ContactID) & "'")
                    If RowCount(vDsContactMaster) <= 0 Then Exit Sub
                End If

                Dim tmpZHPAUTOHPHI As String = vppZHPAUTOHPHI
                vppZHPAUTOHPHI = "N"

                Dim f05HPInstEdit As New Global.Z05HP.f05HPInstEdit
                f05HPInstEdit.setEventAction("ADD")
                f05HPInstEdit.setvEventReferenceComeFrom("HPINSTVIEW")
                f05HPInstEdit.setvEventReferenceHP_AC(HP_AC)
                f05HPInstEdit.setvRecvDate(FirstDueDate)
                f05HPInstEdit.vIsHPAV = True
                f05HPInstEdit.Show()
                f05HPInstEdit.mskRec_dt.Text = FirstDueDate
                f05HPInstEdit.isReturn = IsReturn
                f05HPInstEdit.txtInsnumb.Text = "1"
                f05HPInstEdit.txtInsnumb.Select()
                f05HPInstEdit.txtVoucherNumber.Select()
                f05HPInstEdit.txtPaymentType.Text = PaymentType
                f05HPInstEdit.txtPaymentType.Select()
                f05HPInstEdit.txtCheque.Text = ChequeRef
                f05HPInstEdit.txtCheque.Select()
                f05HPInstEdit.txtBankID.Text = BankID
                f05HPInstEdit.txtBankID.Select()
                f05HPInstEdit.btnSave_Click(New Object, New System.EventArgs)
                VoucherNumber = f05HPInstEdit.txtVoucherNumber.Text
                f05HPInstEdit.Close()
                f05HPInstEdit.Dispose()

                vppZHPAUTOHPHI = tmpZHPAUTOHPHI

                If VoucherNumber.StartsWith("SYS") Then Exit Sub

                strSql = "update m02Recv set ChequeAmount=0,BankAmount=0,BaseAmount=0,comments=comments+CHAR(13)+CHAR(10)+'" & vbCrLf & "Contra from " & VOUCHER_NO & "' where VoucherNumber='" & VoucherNumber & "'"
                cls00Connection.UpdateData(strSql)

                Dim intDetSqlCode = cls02Recv.InitSqlCode("m02RecvDet", "RefType", "StaffId", vpStaffId, vpConnStr)
                If intDetSqlCode = 0 Then
                    MsgBox("Error When Initializing New Record! Please Check Connection")
                    Exit Sub
                End If

                strSql = " UPDATE m02RecvDet SET " &
                        " VoucherNumber ='" & VoucherNumber & "', " &
                        " SubCode='HPAV', " &
                        " MainRefCode ='" & DET_CODE & "'  ," &
                        " RefType ='" & HP_AC & "', " &
                        " Description ='" & DESCRIPTION & "', " &
                        " LedgerCode='" & LEDGER_CODE & "' , " &
                        " SubLedgerCode='" & SUB_LEDGER_CODE & "' , " &
                        " LedgerName='" & LEDGER_NAME & "' , " &
                        " CostCode ='" & REG_NO & "'  ," &
                        " Quantity=-1 , " &
                        " Currency='" & CURRENCY & "' , " &
                        " ExchangeRate=1 , " &
                        " UnitOriginal=" & UNIT_ORIGINAL & " , " &
                        " UnitBase=" & UNIT_ORIGINAL & " , " &
                        " ValueOriginal=-(" & UNIT_ORIGINAL & ") , " &
                        " ValueBase =-(" & UNIT_ORIGINAL & "), " &
                        " AppliedOriginal =-(" & UNIT_ORIGINAL & "), " &
                        " AppliedBase=-(" & UNIT_ORIGINAL & "), " &
                        " TaxBase =-(" & UNIT_ORIGINAL & "), " &
                        " Gst='" & GST_TYPE & "' , " &
                        " GstRate=0 , " &
                        " GstOriginal=0 , " &
                        " GstBase=0 , " &
                        " ContactType='" & GetDsValue(vDsContactMaster, "ContType") & "',  " &
                        " CustCode='" & GetDsValue(vDsContactMaster, "CONTID") & "',  " &
                        " CustName='" & GetDsValue(vDsContactMaster, "CONTNAME") & "',  " &
                        " StaffId='" & vpStaffId & "', " &
                        " EntryDate=CONVERT(SMALLDATETIME,'" & Now.Date & "',103 ), " &
                        " LastAddEditStaff='" & vpStaffId & "', " &
                        " LastAddEdit=CONVERT(SMALLDATETIME,'" & Now.Date & "',103 ) " &
                        " WHERE Code =" & intDetSqlCode

                cls00Connection.UpdateData(strSql)
                cls02GL.UpdateHeader(VoucherNumber, "RECV")

                Dim ds02Recv As DataSet = cls00Connection.getDataSet("select code from m02Recv where VoucherNumber='" & cls00Regional.String_Filter(VoucherNumber) & "'")
                If RowCount(ds02Recv) Then
                    Global.Z02Recv.m02Recv.m02Recv_Update(GetDsValue(ds02Recv, "code"))
                End If

                ds02Recv.Clear()
                ds02Recv.Dispose()

                vDsContactMaster.Clear()
                vDsContactMaster.Dispose()

                vDsHPBlock.Clear()
                vDsHPBlock.Dispose()
            End If

            f02HPAVUpdate.Close()
            f02HPAVUpdate.Dispose()
            dsTmp.Clear()
            dsTmp.Dispose()
        End If
    End Sub

    Private Sub pGenerateARCNJournal(ByVal code As Decimal)
        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT A.VoucherNumber, A.PaymentDate, A.Code, B.RefType, B.LedgerCode, B.Currency, B.ExchangeRate, B.AppliedBase, B.AppliedOriginal, B.LedgerCode, B.SubLedgerCode, B.LedgerName FROM m02Payv A INNER JOIN m02PayvDet B ON A.VoucherNumber=B.VoucherNumber WHERE B.CODE=" & code)
            If RowCount(dsTmp) > 0 Then
                Dim jrnv As mdl02Account.mdl02Jrnv
                Dim journalDate As Date = CDate(GetDsValue(dsTmp, "PaymentDate"))
                Using dsJrnv As DataSet = cls00Connection.getDataSet("SELECT CODE FROM m02Jrnv WHERE DocuType='PAYV' And DocuSubType='ARCN' And DocuSubID='" & code & "' And DocuID='" & cls00Regional.String_Filter(GetDsValue(dsTmp, "VoucherNumber")) & "'")
                    If RowCount(dsJrnv) > 0 Then
                        jrnv = mdl02Account.mdl02Jrnv.GetJrnv(Val(GetDsValue(dsJrnv, "Code")), vpConnStr)
                        cls00Connection.UpdateData("DELETE FROM m02JrnvDet WHERE VoucherNumber='" & cls00Regional.String_Filter(jrnv.VoucherNumber) & "'")
                    Else
                        Dim jrnvCode As Decimal = cls02Jrnv.InitSqlCode("m02Jrnv", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
                        jrnv = New mdl02Account.mdl02Jrnv(jrnvCode)
                        jrnv.Create()
                        jrnv.VoucherNumber = cls00DocControl.DocControl_Add("JV", vppDocWidthJrnv, cls00Regional.Period_Calendar(journalDate))
                    End If
                End Using

                jrnv.PostStatus = "O"
                jrnv.JournalDate = journalDate
                jrnv.CalendarPeriod = cls00Regional.Period_Calendar(jrnv.JournalDate)
                jrnv.GlPeriod = cls00Regional.Period_Accounting(jrnv.CalendarPeriod, False, "")
                jrnv.Comments = ""
                jrnv.DocuType = "PAYV"
                jrnv.DocuID = GetDsValue(dsTmp, "VoucherNumber")
                jrnv.DocuCode = code
                jrnv.DocuSubType = "ARCN"
                jrnv.DocuSubID = code
                jrnv.Save(vpConnStr)

                Using dsARCN As DataSet = cls00Connection.getDataSet("SELECT LedgerCode, SubLedgerCode, LedgerName, ContactType, CustCode, CustName, Currency, ExchangeRate, VoucherNumber FROM m02Sales 
                                                                      WHERE VoucherNumber='" & cls00Regional.String_Filter(GetDsValue(dsTmp, "RefType")) & "'")
                    If RowCount(dsARCN) > 0 Then
                        Dim jrnvDet As mdl02Account.mdl02JrnvDet = New mdl02Account.mdl02JrnvDet(cls02Jrnv.InitSqlCode("m02JrnvDet", "RefType", "StaffId", vpStaffId, vpConnStr))
                        jrnvDet.Create(jrnv.VoucherNumber, "ARIN")

                        jrnvDet.RefType = GetDsValue(dsARCN, "VoucherNumber")
                        jrnvDet.LedgerCode = GetDsValue(dsARCN, "LedgerCode")
                        jrnvDet.SubLedgerCode = GetDsValue(dsARCN, "SubLedgerCode")
                        jrnvDet.LedgerName = GetDsValue(dsARCN, "LedgerName")
                        jrnvDet.ContactType = GetDsValue(dsARCN, "ContactType")
                        jrnvDet.CustCode = GetDsValue(dsARCN, "CustCode")
                        jrnvDet.CustName = GetDsValue(dsARCN, "CustName")
                        jrnvDet.Quantity = 1
                        jrnvDet.Currency = GetDsValue(dsARCN, "Currency")
                        jrnvDet.ExchangeRate = Val(GetDsValue(dsARCN, "ExchangeRate"))
                        jrnvDet.CreditOriginal = Val(GetDsValue(dsTmp, "AppliedOriginal")) * -1
                        jrnvDet.CreditBase = Val(GetDsValue(dsTmp, "AppliedBase")) * -1
                        jrnvDet.DebitOriginal = 0
                        jrnvDet.DebitBase = 0

                        jrnvDet.Save(vpConnStr)

                        jrnvDet = New mdl02Account.mdl02JrnvDet(cls02Jrnv.InitSqlCode("m02JrnvDet", "RefType", "StaffId", vpStaffId, vpConnStr))
                        jrnvDet.Create(jrnv.VoucherNumber, "ARCN")

                        jrnvDet.RefType = GetDsValue(dsTmp, "VoucherNumber")
                        jrnvDet.LedgerCode = GetDsValue(dsTmp, "LedgerCode")
                        jrnvDet.SubLedgerCode = GetDsValue(dsTmp, "SubLedgerCode")
                        jrnvDet.LedgerName = GetDsValue(dsTmp, "LedgerName")
                        jrnvDet.Quantity = 1
                        jrnvDet.Currency = GetDsValue(dsTmp, "Currency")
                        jrnvDet.ExchangeRate = Val(GetDsValue(dsTmp, "ExchangeRate"))
                        jrnvDet.CreditOriginal = Val(GetDsValue(dsTmp, "AppliedOriginal"))
                        jrnvDet.CreditBase = Val(GetDsValue(dsTmp, "AppliedBase"))
                        jrnvDet.DebitOriginal = 0
                        jrnvDet.DebitBase = 0

                        jrnvDet.Save(vpConnStr)

                        Call cls02GL.UpdateHeader(jrnv.VoucherNumber, "JRNV")
                        Global.z02Jrnv.m02Jrnv_Update(jrnv.Code, False, New z00DocuKey(GetDsValue(dsTmp, "VoucherNumber"), "PAYV"))
                    End If
                End Using
            End If
        End Using
    End Sub

    Private Sub pReverseARCNJournal(ByVal voucherNumber As String, ByVal code As Decimal)
        Using dsJrnv As DataSet = cls00Connection.getDataSet("SELECT VoucherNumber, CODE FROM m02Jrnv WHERE DocuType='PAYV' And DocuSubType='ARCN' And DocuSubID='" & code & "' And DocuID='" & cls00Regional.String_Filter(voucherNumber) & "'")
            If RowCount(dsJrnv) > 0 Then
                Global.z02Jrnv.m02Jrnv_Reverse(Val(GetDsValue(dsJrnv, "CODE")), False, New z00DocuKey(voucherNumber, "PAYV"))
                cls00Connection.UpdateData("UPDATE m02Jrnv SET PostStatus='V' WHERE CODE=" & Val(GetDsValue(dsJrnv, "CODE")))
                cls00Connection.UpdateData("DELETE FROM m02JrnvDet WHERE VoucherNumber='" & cls00Regional.String_Filter(GetDsValue(dsJrnv, "VoucherNumber")) & "'")
            End If
        End Using
    End Sub

#Region "PAYV-JOURNAL"

    Private Sub pUpdatePayvJournal(ByVal pAction As String, ByVal pHP_AC As String, ByVal pPoDetCode As Decimal, ByVal pPayvNo As String, ByVal pPayvDate As String)
        If pAction = "U" Then
            Dim ds05HP As DataSet = cls00Connection.getDataSetZW("SELECT * FROM HpMast01 WHERE HP_AC='" & cls00Regional.String_Filter(pHP_AC) & "'")
            If RowCount(ds05HP) > 0 Then
                Dim PayvDate As Date = Now
                If IsDate(PayvDate) Then PayvDate = CDate(PayvDate)
                Call pGeneratePayvJournal(ds05HP, pPoDetCode, pPayvNo, PayvDate)
            End If

            ds05HP.Clear()
            ds05HP.Dispose()
        Else
            Call pReversePayvJournal(pPayvNo)
        End If
    End Sub

    Private Sub pGeneratePayvJournal(ByVal pDs05HP As DataSet, ByVal pPoDetCode As Decimal, ByVal pPayvNo As String, ByVal pPayvDate As Date)
        Dim ds02Payable As DataSet = cls00Connection.getDataSet("SELECT * FROM m02Payable WHERE VoucherNumber='" & GetDsValue(pDs05HP, "GSTPayableNo") & "'")
        If RowCount(ds02Payable) <= 0 Then Exit Sub

        Dim PayvNo As String = pGeneratePayvJournalHeader(pDs05HP, ds02Payable, pPayvNo, pPayvDate)
        Call pGeneratePayvJournalAPIN(ds02Payable, PayvNo)
        Call pGeneratePayvJournalDIST(ds02Payable, PayvNo)

        Call cls02GL.UpdateHeader(PayvNo, "PAYV")
        Call Global.z02Payv.M02PAYV_UPDATE(cls00Common.pGetSqlCode("m02Payv", "VoucherNumber", PayvNo, vpConnStr), False)

        cls00Connection.UpdateData("UPDATE m02PayvDet SET RefPayvNo='" & cls00Regional.String_Filter(PayvNo) & "' WHERE CODE=" & pPoDetCode)

        ds02Payable.Clear()
        ds02Payable.Dispose()

    End Sub

    Private Function pGeneratePayvJournalHeader(ByVal pDs05HP As DataSet, ByVal pDs02Payable As DataSet, ByVal pPayvNo As String, ByVal pPayvDate As Date) As String
        pGeneratePayvJournalHeader = ""

        Dim intSqlCode As Integer = 0
        Dim BankId, VoucherNumber, CalendarPeriod, GlPeriod, PaymentType, Cheque, ContactType, CustCode, CustName As String
        Dim Addr1 As String = "", Addr2 As String = "", Addr3 As String = "", Addr4 As String = "",
            LedgerCode As String = "", SubLedgerCode As String = "", Comments As String = ""

        BankId = vppContraPayvBankID
        CalendarPeriod = cls00Regional.Period_Calendar(pPayvDate)
        GlPeriod = cls00Regional.Period_Accounting(CalendarPeriod)
        PaymentType = vppContraPayvPayType
        Cheque = vppContraPayvRef
        ContactType = GetDsValue(pDs02Payable, "ContactType")
        CustCode = GetDsValue(pDs02Payable, "CustCode")
        CustName = GetDsValue(pDs02Payable, "CustName")
        If pPayvNo = "" Then
            VoucherNumber = cls00DocControl.DocControl_Add(cls02bank.Bank_Prefix("PAYV", BankId), vppDocWidthPayv, CalendarPeriod)
            intSqlCode = cls02Payv.InitSqlCode("m02Payv", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
        Else
            VoucherNumber = pPayvNo
            intSqlCode = cls00Common.pGetSqlCode("m02Payv", "VoucherNumber", VoucherNumber, vpConnStr)
        End If

        Comments = "Disbursement HP : " & GetDsValue(pDs05HP, "HP_AC") & vbCrLf & "Reg No : " & GetDsValue(pDs05HP, "Reg_No")

        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m03ContactMaster WHERE ContID='" & cls00Regional.String_Filter(GetDsValue(pDs02Payable, "CustCode")) & "'")
        If RowCount(dsTmp) > 0 Then
            Addr1 = GetDsValue(dsTmp, "ContBILLAddress1")
            Addr2 = GetDsValue(dsTmp, "ContBILLStreet")
            Addr3 = GetDsValue(dsTmp, "ContBILLBuilding")
            Addr4 = GetDsValue(dsTmp, "ContBILLCountry") & "  " & GetDsValue(dsTmp, "ContBILLPostal")
        End If
        dsTmp.Clear()

        dsTmp = cls00Connection.getDataSet("SELECT * FROM m02Bank WHERE BankId = '" & cls00Regional.String_Filter(BankId) & "'")
        If RowCount(dsTmp) > 0 Then
            LedgerCode = GetDsValue(dsTmp, "LedgerCode")
            SubLedgerCode = GetDsValue(dsTmp, "SubLedgerCode")
        End If

        dsTmp.Clear()
        dsTmp.Dispose()

        InsertHeader(VoucherNumber, pPayvDate, CalendarPeriod, GlPeriod, "O", "O", "O", ContactType, CustCode, CustName,
                                            ContactType, CustCode, CustName, Cheque, pPayvDate, GetDsValue(pDs02Payable, "Currency"), 0, BankId,
                                            1, 0, 1, 0, 0, 0, LedgerCode, SubLedgerCode, cls02GL.COA_LedgerName(LedgerCode, SubLedgerCode),
                                            Comments, vpStaffId, Now, vpStaffId, Now, Addr1, Addr2, Addr3, Addr4, "", pPayvDate, "", "O", intSqlCode)

        Call cls00Common.pProcessNullFields("m02Payv", vpConnStr, "code=" & intSqlCode)

        pGeneratePayvJournalHeader = VoucherNumber
    End Function

    Private Sub pGeneratePayvJournalAPIN(ByVal pDs02Payable As DataSet, ByVal pPayvNo As String)

        Dim Description As String = "Payment CONTRA : CONTRA for " & GetDsValue(pDs02Payable, "VoucherNumber")
        Dim ItemSubCode As String = "", LedgerCode As String = "", LedgerName As String = ""

        LedgerCode = GetDsValue(pDs02Payable, "LedgerCode")
        LedgerName = cls02GL.COA_LedgerName(LedgerCode, "")
        Dim intSqlCode As Decimal = cls02Payv.InitSqlCode("m02PayvDet", "RefType", "StaffId", vpStaffId, vpConnStr)
        If intSqlCode = 0 Then Exit Sub
        Dim BalanceBase As Decimal = Val(GetDsValue(pDs02Payable, "AppliedBase"))

        Call InsertDetail(pPayvNo, "APIN", GetDsValue(pDs02Payable, "VoucherNumber"), "", "", LedgerCode, "", LedgerName, "", "", "",
                                                  "", "", "", "", IIf(vppTaxCountry.ToUpper = "MALAYSIA", "MY_NA", "NA"), 0, 1, "", 1, BalanceBase, GetDsValue(pDs02Payable, "Currency"),
                                                  0, BalanceBase, BalanceBase, 0, 0, BalanceBase, BalanceBase, BalanceBase, BalanceBase, Description,
                                                  "", 0, 0, 0, 0, 0, 0, 0, 0, "", GetDsValue(pDs02Payable, "ContactType"), GetDsValue(pDs02Payable, "CustCode"),
                                                  vpStaffId, Now, Now, vpStaffId, intSqlCode)

        Call DBSetNull2Zero("m02PayvDet", "Code", intSqlCode)
    End Sub

    Private Sub pGeneratePayvJournalDIST(ByVal pDs02Payable As DataSet, ByVal pPayvNo As String)

        Dim Description As String = "CONTRA for " & GetDsValue(pDs02Payable, "VoucherNumber")
        Dim ItemSubCode As String = "", LedgerCode As String = "", SubLedgerCode As String = "", LedgerName As String = "",
            Currency As String = "", UnitMs As String = ""


        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT A.*, " &
                       "B.LedgerName " &
                       "FROM m02RefMonitor A LEFT OUTER JOIN " &
                       "m02ChartOfAccounts B ON " &
                       "A.LedgerCode = B.LedgerCode AND " &
                       "A.SubLedgerCode = B.SubLedgerCode WHERE 1=1 And RefType='" & cls00Regional.String_Filter(GSHPInvoiceContra) & "'")
        If RowCount(dsTmp) > 0 Then
            LedgerCode = GetDsValue(dsTmp, "LedgerCode")
            SubLedgerCode = GetDsValue(dsTmp, "SubLedgerCode")

            Currency = GetDsValue(dsTmp, "Currency")
            UnitMs = GetDsValue(dsTmp, "UnitMeasure")
        End If
        LedgerName = cls02GL.COA_LedgerName(LedgerCode, SubLedgerCode)

        Dim intSqlCode As Decimal = cls02Payv.InitSqlCode("m02PayvDet", "RefType", "StaffId", vpStaffId, vpConnStr)
        If intSqlCode = 0 Then Exit Sub
        Dim BalanceBase As Decimal = Val(GetDsValue(pDs02Payable, "AppliedBase"))

        Call InsertDetail(pPayvNo, "DIST", GSHPInvoiceContra, "", "", LedgerCode, SubLedgerCode, LedgerName, "", "", "",
                                                  "", "", "", "", IIf(vppTaxCountry.ToUpper = "MALAYSIA", "MY_NA", "NA"), 0, -1, UnitMs, 1, -BalanceBase, Currency,
                                                  0, BalanceBase, BalanceBase, 0, 0, -BalanceBase, -BalanceBase, -BalanceBase, -BalanceBase, Description,
                                                  "", 0, 0, 0, 0, 0, 0, 0, 0, "", GetDsValue(pDs02Payable, "ContactType"), GetDsValue(pDs02Payable, "CustCode"),
                                                  vpStaffId, Now, Now, vpStaffId, intSqlCode)

        Call DBSetNull2Zero("m02PayvDet", "Code", intSqlCode)
    End Sub

    Private Sub pReversePayvJournal(ByVal pPayvNo As String)
        Global.z02Payv.M02PAYV_REVERSE(cls00Common.pGetSqlCode("m02Payv", "VoucherNumber", pPayvNo, vpConnStr), False)
        cls00Connection.UpdateData("DELETE FROM m02PayvDet WHERE VoucherNumber='" & cls00Regional.String_Filter(pPayvNo) & "'")
        cls00Connection.UpdateData("UPDATE m02Payv SET PostStatus='V' WHERE VoucherNumber='" & cls00Regional.String_Filter(pPayvNo) & "'")
    End Sub

#End Region

#Region "RECV-JOURNAL"

    Private Sub pUpdateRecvJournal(ByVal pAction As String, ByVal pHP_AC As String, ByVal pPoDetCode As Decimal, ByVal pRecvNo As String, ByVal pRecvDate As String)
        If pAction = "U" Then
            Dim ds05HP As DataSet = cls00Connection.getDataSetZW("SELECT * FROM HpMast01 WHERE HP_AC='" & cls00Regional.String_Filter(pHP_AC) & "'")
            If RowCount(ds05HP) > 0 Then
                Dim RecvDate As Date = Now
                If IsDate(pRecvDate) Then RecvDate = CDate(pRecvDate)
                Call pGenerateRecvJournal(ds05HP, pPoDetCode, pRecvNo, RecvDate)
            End If

            ds05HP.Clear()
            ds05HP.Dispose()
        Else
            Call pReverseRecvJournal(pRecvNo)
        End If
    End Sub

    Private Sub pGenerateRecvJournal(ByVal pDs05HP As DataSet, ByVal pPoDetCode As Decimal, ByVal pRecvNo As String, ByVal pRecvDate As Date)
        Dim ds02Sales As DataSet = cls00Connection.getDataSet("SELECT * FROM m02Sales WHERE VoucherNumber='" & GetDsValue(pDs05HP, "GSTInvNo") & "'")
        If RowCount(ds02Sales) <= 0 Then Exit Sub

        Dim RecvNo As String = pGenerateRecvJournalHeader(pDs05HP, ds02Sales, pRecvNo, pRecvDate)
        Call pGenerateRecvJournalARIN(ds02Sales, RecvNo)
        Call pGenerateRecvJournalDIST(ds02Sales, RecvNo)

        Call cls02GL.UpdateHeader(RecvNo, "RECV")
        Call Global.Z02Recv.m02Recv_Update_NoPrompt(cls00Common.pGetSqlCode("m02Recv", "VoucherNumber", RecvNo, vpConnStr), False)

        cls00Connection.UpdateData("UPDATE m02PayvDet SET RefDoc='" & cls00Regional.String_Filter(RecvNo) & "' WHERE CODE=" & pPoDetCode)

        ds02Sales.Clear()
        ds02Sales.Dispose()

    End Sub

    Private Function pGenerateRecvJournalHeader(ByVal pDs05HP As DataSet, ByVal pDs02Sales As DataSet, ByVal pRecvNo As String, ByVal pRecvDate As Date) As String
        pGenerateRecvJournalHeader = ""

        Dim intSqlCode As Integer = 0
        Dim BankId, VoucherNumber, CalendarPeriod, GlPeriod, PaymentType, Cheque, ContactType, CustCode, CustName As String
        Dim Addr1 As String = "", Addr2 As String = "", Addr3 As String = "", Addr4 As String = "",
            LedgerCode As String = "", SubLedgerCode As String = "", Comments As String = ""

        BankId = vppContraRecvBankID
        CalendarPeriod = cls00Regional.Period_Calendar(pRecvDate)
        GlPeriod = cls00Regional.Period_Accounting(CalendarPeriod)
        PaymentType = vppContraRecvPayType
        Cheque = vppContraRecvRef
        ContactType = GetDsValue(pDs02Sales, "ContactType")
        CustCode = GetDsValue(pDs02Sales, "CustCode")
        CustName = GetDsValue(pDs02Sales, "CustName")
        If pRecvNo = "" Then
            If cls02bank.m02Bank_WithCalPeriod("RECV", BankId) = True Then
                VoucherNumber = cls00DocControl.DocControl_Add(cls02bank.Bank_Prefix("RECV", BankId), vppDocWidthRecv, CalendarPeriod)
                intSqlCode = cls02Recv.InitSqlCode("m02Recv", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
            Else
                VoucherNumber = pRecvNo
                intSqlCode = cls00Common.pGetSqlCode("m02Recv", "VoucherNumber", VoucherNumber, vpConnStr)
            End If
        Else
            VoucherNumber = pRecvNo
        End If

        Comments = "Disbursement HP : " & GetDsValue(pDs05HP, "HP_AC") & vbCrLf & "Reg No : " & GetDsValue(pDs05HP, "Reg_No")

        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m03ContactMaster WHERE ContID='" & cls00Regional.String_Filter(GetDsValue(pDs02Sales, "CustCode")) & "'")
        If RowCount(dsTmp) > 0 Then
            Addr1 = GetDsValue(dsTmp, "ContBILLAddress1")
            Addr2 = GetDsValue(dsTmp, "ContBILLStreet")
            Addr3 = GetDsValue(dsTmp, "ContBILLBuilding")
            Addr4 = GetDsValue(dsTmp, "ContBILLCountry") & "  " & GetDsValue(dsTmp, "ContBILLPostal")
        End If
        dsTmp.Clear()

        dsTmp = cls00Connection.getDataSet("SELECT * FROM m02Bank WHERE BankId = '" & cls00Regional.String_Filter(BankId) & "'")
        If RowCount(dsTmp) > 0 Then
            LedgerCode = GetDsValue(dsTmp, "LedgerCode")
            SubLedgerCode = GetDsValue(dsTmp, "SubLedgerCode")
        End If

        dsTmp.Clear()
        dsTmp.Dispose()

        cls02Recv.InsertHeader(VoucherNumber, pRecvDate, CalendarPeriod, GlPeriod, "O", "O", "O", ContactType, CustCode, CustName,
                                            ContactType, CustCode, CustName, Cheque, pRecvDate, GetDsValue(pDs02Sales, "Currency"), 0, BankId,
                                            1, 0, 1, 0, 0, 0, LedgerCode, SubLedgerCode, cls02GL.COA_LedgerName(LedgerCode, SubLedgerCode),
                                            Comments, vpStaffId, Now, vpStaffId, Now, Addr1, Addr2, Addr3, Addr4, "", pRecvDate, "", "O", intSqlCode)

        Call cls00Common.pProcessNullFields("m02Recv", vpConnStr, "code=" & intSqlCode)

        pGenerateRecvJournalHeader = VoucherNumber
    End Function

    Private Sub pGenerateRecvJournalARIN(ByVal pDs02Sales As DataSet, ByVal pRecvNo As String)

        Dim Description As String = "Received CONTRA : CONTRA for " & GetDsValue(pDs02Sales, "VoucherNumber")
        Dim ItemSubCode As String = "", LedgerCode As String = "", LedgerName As String = ""

        LedgerCode = GetDsValue(pDs02Sales, "LedgerCode")
        LedgerName = cls02GL.COA_LedgerName(LedgerCode, "")
        Dim intSqlCode As Decimal = cls02Recv.InitSqlCode("m02RecvDet", "RefType", "StaffId", vpStaffId, vpConnStr)
        If intSqlCode = 0 Then Exit Sub
        Dim BalanceBase As Decimal = Val(GetDsValue(pDs02Sales, "AppliedBase"))

        Call cls02Recv.InsertDetail(pRecvNo, "ARIN", GetDsValue(pDs02Sales, "VoucherNumber"), "", "", LedgerCode, "", LedgerName, "", "", "",
                                                  "", "", "", "", IIf(vppTaxCountry.ToUpper = "MALAYSIA", "MY_NA", "NA"), 0, 1, "", 1, BalanceBase, GetDsValue(pDs02Sales, "Currency"),
                                                  0, BalanceBase, BalanceBase, 0, 0, BalanceBase, BalanceBase, BalanceBase, BalanceBase, BalanceBase, BalanceBase, Description,
                                                  "", 0, 0, 0, 0, 0, 0, 0, 0, "", "", GetDsValue(pDs02Sales, "ContactType"), GetDsValue(pDs02Sales, "CustCode"),
                                                  vpStaffId, Now, Now, vpStaffId, intSqlCode)

        Call DBSetNull2Zero("m02RecvDet", "Code", intSqlCode)
    End Sub

    Private Sub pGenerateRecvJournalDIST(ByVal pDs02Sales As DataSet, ByVal pRecvNo As String)

        Dim Description As String = "CONTRA for " & GetDsValue(pDs02Sales, "VoucherNumber")
        Dim ItemSubCode As String = "", LedgerCode As String = "", SubLedgerCode As String = "", LedgerName As String = "",
            Currency As String = "", UnitMs As String = ""


        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT A.*, " &
                       "B.LedgerName " &
                       "FROM m02RefMonitor A LEFT OUTER JOIN " &
                       "m02ChartOfAccounts B ON " &
                       "A.LedgerCode = B.LedgerCode AND " &
                       "A.SubLedgerCode = B.SubLedgerCode WHERE 1=1 And RefType='" & cls00Regional.String_Filter(GSHPInvoiceContra) & "'")
        If RowCount(dsTmp) > 0 Then
            LedgerCode = GetDsValue(dsTmp, "LedgerCode")
            SubLedgerCode = GetDsValue(dsTmp, "SubLedgerCode")

            Currency = GetDsValue(dsTmp, "Currency")
            UnitMs = GetDsValue(dsTmp, "UnitMeasure")
        End If
        LedgerName = cls02GL.COA_LedgerName(LedgerCode, SubLedgerCode)

        Dim intSqlCode As Decimal = cls02Recv.InitSqlCode("m02RecvDet", "RefType", "StaffId", vpStaffId, vpConnStr)
        If intSqlCode = 0 Then Exit Sub
        Dim BalanceBase As Decimal = Val(GetDsValue(pDs02Sales, "AppliedBase"))

        Call cls02Recv.InsertDetail(pRecvNo, "DIST", GSHPInvoiceContra, "", "", LedgerCode, SubLedgerCode, LedgerName, "", "", "",
                                                  "", "", "", "", IIf(vppTaxCountry.ToUpper = "MALAYSIA", "MY_NA", "NA"), 0, -1, UnitMs, 1, -BalanceBase, Currency,
                                                  0, BalanceBase, BalanceBase, 0, 0, -BalanceBase, -BalanceBase, -BalanceBase, -BalanceBase, -BalanceBase, -BalanceBase, Description,
                                                  "", 0, 0, 0, 0, 0, 0, 0, 0, "", "", GetDsValue(pDs02Sales, "ContactType"), GetDsValue(pDs02Sales, "CustCode"),
                                                  vpStaffId, Now, Now, vpStaffId, intSqlCode)

        Call DBSetNull2Zero("m02RecvDet", "Code", intSqlCode)
    End Sub

    Private Sub pReverseRecvJournal(ByVal pRecvNo As String)
        Global.Z02Recv.m02Recv_Reverse(cls00Common.pGetSqlCode("m02Recv", "VoucherNumber", pRecvNo, vpConnStr), False)
        cls00Connection.UpdateData("DELETE FROM m02RecvDet WHERE VoucherNumber='" & cls00Regional.String_Filter(pRecvNo) & "'")
        cls00Connection.UpdateData("UPDATE m02Recv SET PostStatus='V' WHERE VoucherNumber='" & cls00Regional.String_Filter(pRecvNo) & "'")
    End Sub

#End Region

#Region "BLOCK DISCOUNT"
    Public Function pHPFIHPFS_CheckTrans(ByVal vVoucherNumber As String, Optional ByRef vBlockNo As String = "") As String
        pHPFIHPFS_CheckTrans = ""
        Dim dsHPFI_HPFSDist As New DataSet
        dsHPFI_HPFSDist = pRecDistHPFI_HPFS(vVoucherNumber)
        For i = 0 To RowCount(dsHPFI_HPFSDist) - 1
            If GetDsValue(dsHPFI_HPFSDist, "SubCode", i) = "HPFI" Or GetDsValue(dsHPFI_HPFSDist, "SubCode", i) = "HPFS" Then
                Dim lLstTranx As String = cls05BD.HPBTRN01_IsLastTranx(GetDsValue(dsHPFI_HPFSDist, "RefType", i), GetDsValue(dsHPFI_HPFSDist, "code", i), vVoucherNumber)

                If lLstTranx.Trim <> "" Then
                    If lLstTranx = GetDsValue(dsHPFI_HPFSDist, "code", i) Then
                        pHPFIHPFS_CheckTrans = "NOT ZACCOUNT"
                    Else
                        vBlockNo = GetDsValue(dsHPFI_HPFSDist, "RefType", i)
                        pHPFIHPFS_CheckTrans = "NOT LAST TRANS"
                    End If

                    Exit Function
                End If
            End If
        Next i
        dsHPFI_HPFSDist.Clear()
        dsHPFI_HPFSDist.Dispose()
    End Function

    Private Function pRecDistHPFI_HPFS(ByVal vVouchernumber As String) As DataSet
        pRecDistHPFI_HPFS = Nothing
        Try
            Dim vDsStrDIST As String, vDs02RecvDist As DataSet
            vDsStrDIST = "SELECT * FROM m02PayvDet WHERE VoucherNumber = '" & vVouchernumber & "' AND (SubCode ='HPFI' OR SubCode='HPFS')"
            vDs02RecvDist = cls00Connection.getDataSet(vDsStrDIST, vpConnStr)
            Return vDs02RecvDist
        Catch ex As Exception
            MsgBox("<f02Recv.pRecDistHPFI_HPFS> " & ex.Message)
        End Try
    End Function
#End Region

#Region "INSERT FUNCTION"

    Public Function InsertHeader(ByVal vVoucherNumber As String,
                                                                                           ByVal vPaymentDate As Date,
                                                                                           ByVal vCalendarPeriod As String,
                                                                                           ByVal vGlPeriod As String,
                                                                                           ByVal vGlStatus As String,
                                                                                           ByVal vBankStatus As String,
                                                                                           ByVal vPaymentType As String,
                                                                                           ByVal vContactType As String,
                                                                                           ByVal vCustomerCode As String,
                                                                                           ByVal vPaymentTo As String,
                                                                                           ByVal vContactTypeAcc As String,
                                                                                           ByVal vCustomerCodeAcc As String,
                                                                                           ByVal vPaymentToAcc As String,
                                                                                           ByVal vCheque As String,
                                                                                           ByVal vChequeDate As Date,
                                                                                           ByVal vChequeCurrency As String,
                                                                                           ByVal vChequeAmount As Double,
                                                                                           ByVal vBankId As String,
                                                                                           ByVal vBankExchangeRate As Double,
                                                                                           ByVal vBankAmount As Double,
                                                                                           ByVal vExchangeRate As Double,
                                                                                           ByVal vBaseAmount As Double,
                                                                                           ByVal vAppliedBase As Double,
                                                                                           ByVal vAppliedOriginal As Double,
                                                                                           ByVal vLedgerCode As String,
                                                                                           ByVal vSubLedgerCode As String,
                                                                                           ByVal vLedgername As String,
                                                                                           ByVal vComments As String,
                                                                                           ByVal vstaffid As String,
                                                                                           ByVal vEntryDate As Date,
                                                                                           ByVal vLastAddEditStaff As String,
                                                                                           ByVal vLastAddEdit As Date,
                                                                                           ByVal vAddr1 As String,
                                                                                           ByVal vAddr2 As String,
                                                                                           ByVal vAddr3 As String,
                                                                                           ByVal vAddr4 As String,
                                                                                           ByVal vBranch As String,
                                                                                           ByVal vBankDate As Date,
                                                                                           ByVal vLocation As String,
                                                                                           ByVal vPostStatus As String,
                                                                                           ByVal vcode As Decimal) As Boolean
        InsertHeader = False

        Dim strSql As String = "UPDATE m02Payv set " &
                                    " VoucherNumber =@txtVoucherNumber, " &
                                    " PaymentDate=@txtPaymentDate , " &
                                    " CalendarPeriod=@txtCalendarPeriod ," &
                                    " GlPeriod=@txtGlPeriod, " &
                                    " GlStatus=@txtGlStatus," &
                                    " BankStatus=@txtBankStatus, " &
                                    " PaymentType =@txtPaymentType, " &
                                    " ContactType=@txtContactType, " &
                                    " CustomerCode=@txtCustomerCode, " &
                                    " PaymentTo=@txtPaymentTo, " &
                                    " ContactTypeAcc=@txtAccContactType, " &
                                    " CustomerCodeAcc=@txtAccId, " &
                                    " PaymentToAcc=@txtPaymentToAcc, " &
                                    " Cheque=@txtCheque , " &
                                    " ChequeDate=@txtChequeDate, " &
                                    " ChequeCurrency=@txtChqCurrency, " &
                                    " ChequeAmount=@txtChequeAmount, " &
                                    " BankId=@txtBankId , " &
                                    " BankExchangeRate=@txtBankExchangeRate, " &
                                    " BankAmount=@txtBankAmount, " &
                                    " ExchangeRate=@txtBaseExchangeRate, " &
                                    " BaseAmount=@txtBaseAmount, " &
                                    " AppliedBase=@txtAppliedBase, " &
                                    " AppliedOriginal=@vAppliedOriginal, " &
                                    " LedgerCode=@vLedgerCode, " &
                                    " SubLedgerCode=@vSubLedgerCode, " &
                                    " Ledgername=@vLedgername, " &
                                    " Comments=@txtComments, " &
                                    " StaffId=@txtStaffId, " &
                                    " EntryDate=@txtEntryDate , " &
                                    " LastAddEditStaff=@txtLastAddEditStaff, " &
                                    " LastAddEdit=@txtLastAddEdit, " &
                                    " Addr1=@txtAddr1, " &
                                    " Addr2=@txtAddr2, " &
                                    " Addr3=@txtAddr3, " &
                                    " Addr4=@txtAddr4, " &
                                    " Branch=@txtBankBranch, " &
                                    " BankDate=@txtBankDate, " &
                                    " Location=@txtLocation, " &
                                    " PostStatus=@txtPostStatus " &
                                    " WHERE CODE =@CODE "

        Try
            ' Establish Connection
            Dim conn As New SqlConnection(vpConnStr)
            conn.Open()

            Dim dsFieldLength As DataSet = pGetTableFields("m02Payv", vpConnStr)

            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            ' Add Command Parameters 
            cmdSql.Parameters.Add(New SqlParameter("@txtVoucherNumber", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtPaymentDate", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@txtCalendarPeriod", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtGlPeriod", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtGlStatus", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtBankStatus", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtPaymentType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtContactType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtCustomerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtPaymentTo", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtAccContactType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtAccId", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtPaymentToAcc", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtCheque", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtChequeDate", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@txtChqCurrency", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtChequeAmount", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtBankId", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtBankExchangeRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtBankAmount", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtBaseExchangeRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtBaseAmount", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtAppliedBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vAppliedOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vSubLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vLedgername", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtComments", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtStaffId", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtEntryDate", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@txtLastAddEditStaff", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtLastAddEdit", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@txtAddr1", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtAddr2", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtAddr3", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtAddr4", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtBankBranch", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtBankDate", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@txtLocation", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtPostStatus", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@code", SqlDbType.Decimal))

            ' Set Parameter Values
            cmdSql.Parameters("@txtVoucherNumber").Value = Strings.Left(vVoucherNumber, pGetFieldLength(dsFieldLength, "VoucherNumber"))
            cmdSql.Parameters("@txtPaymentDate").Value = vPaymentDate
            cmdSql.Parameters("@txtCalendarPeriod").Value = Strings.Left(vCalendarPeriod, pGetFieldLength(dsFieldLength, "CalendarPeriod"))
            cmdSql.Parameters("@txtGlPeriod").Value = Strings.Left(vGlPeriod, pGetFieldLength(dsFieldLength, "GlPeriod"))
            cmdSql.Parameters("@txtGlStatus").Value = Strings.Left(vGlStatus, pGetFieldLength(dsFieldLength, "GlStatus"))
            cmdSql.Parameters("@txtBankStatus").Value = Strings.Left(vBankStatus, pGetFieldLength(dsFieldLength, "BankStatus"))
            cmdSql.Parameters("@txtPaymentType").Value = Strings.Left(vPaymentType, pGetFieldLength(dsFieldLength, "PaymentType"))
            cmdSql.Parameters("@txtContactType").Value = Strings.Left(vContactType, pGetFieldLength(dsFieldLength, "ContactType"))
            cmdSql.Parameters("@txtCustomerCode").Value = Strings.Left(vCustomerCode, pGetFieldLength(dsFieldLength, "CustomerCode"))
            cmdSql.Parameters("@txtPaymentTo").Value = Strings.Left(vPaymentTo, pGetFieldLength(dsFieldLength, "PaymentTo"))
            cmdSql.Parameters("@txtAccContactType").Value = Strings.Left(vContactTypeAcc, pGetFieldLength(dsFieldLength, "ContactTypeAcc"))
            cmdSql.Parameters("@txtAccId").Value = Strings.Left(vCustomerCodeAcc, pGetFieldLength(dsFieldLength, "CustomerCodeAcc"))
            cmdSql.Parameters("@txtPaymentToAcc").Value = Strings.Left(vPaymentToAcc, pGetFieldLength(dsFieldLength, "PaymentToAcc"))
            cmdSql.Parameters("@txtCheque").Value = Strings.Left(vCheque, pGetFieldLength(dsFieldLength, "Cheque"))
            cmdSql.Parameters("@txtChequeDate").Value = vChequeDate
            cmdSql.Parameters("@txtChqCurrency").Value = Strings.Left(vChequeCurrency, pGetFieldLength(dsFieldLength, "ChequeCurrency"))
            cmdSql.Parameters("@txtChequeAmount").Value = vChequeAmount
            cmdSql.Parameters("@txtBankId").Value = Strings.Left(vBankId, pGetFieldLength(dsFieldLength, "BankId"))
            cmdSql.Parameters("@txtBankExchangeRate").Value = vBankExchangeRate
            cmdSql.Parameters("@txtBankAmount").Value = vBankAmount
            cmdSql.Parameters("@txtBaseExchangeRate").Value = vExchangeRate
            cmdSql.Parameters("@txtBaseAmount").Value = vBaseAmount
            cmdSql.Parameters("@txtAppliedBase").Value = vAppliedBase
            cmdSql.Parameters("@vAppliedOriginal").Value = vAppliedOriginal
            cmdSql.Parameters("@vLedgerCode").Value = Strings.Left(vLedgerCode, pGetFieldLength(dsFieldLength, "LedgerCode"))
            cmdSql.Parameters("@vSubLedgerCode").Value = Strings.Left(vSubLedgerCode, pGetFieldLength(dsFieldLength, "SubLedgerCode"))
            cmdSql.Parameters("@vLedgername").Value = Strings.Left(vLedgername, pGetFieldLength(dsFieldLength, "Ledgername"))
            cmdSql.Parameters("@txtComments").Value = Strings.Left(vComments, pGetFieldLength(dsFieldLength, "Comments"))
            cmdSql.Parameters("@txtStaffId").Value = Strings.Left(vstaffid, pGetFieldLength(dsFieldLength, "StaffId"))
            cmdSql.Parameters("@txtEntryDate").Value = vEntryDate
            cmdSql.Parameters("@txtLastAddEditStaff").Value = Strings.Left(vLastAddEditStaff, pGetFieldLength(dsFieldLength, "LastAddEditStaff"))
            cmdSql.Parameters("@txtLastAddEdit").Value = vLastAddEdit
            cmdSql.Parameters("@txtAddr1").Value = Strings.Left(vAddr1, pGetFieldLength(dsFieldLength, "Addr1"))
            cmdSql.Parameters("@txtAddr2").Value = Strings.Left(vAddr2, pGetFieldLength(dsFieldLength, "Addr2"))
            cmdSql.Parameters("@txtAddr3").Value = Strings.Left(vAddr3, pGetFieldLength(dsFieldLength, "Addr3"))
            cmdSql.Parameters("@txtAddr4").Value = Strings.Left(vAddr4, pGetFieldLength(dsFieldLength, "Addr4"))
            cmdSql.Parameters("@txtBankBranch").Value = Strings.Left(vBranch, pGetFieldLength(dsFieldLength, "Branch"))
            cmdSql.Parameters("@txtBankDate").Value = vBankDate
            cmdSql.Parameters("@txtLocation").Value = Strings.Left(vLocation, pGetFieldLength(dsFieldLength, "Location"))
            cmdSql.Parameters("@txtPostStatus").Value = Strings.Left(vPostStatus, pGetFieldLength(dsFieldLength, "PostStatus"))
            cmdSql.Parameters("@code").Value = vcode


            ' Execute Query
            cmdSql.ExecuteNonQuery()
            InsertHeader = True

            ' Close Connection 
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function InsertDetail(ByVal DVoucherNumber As String,
                                                                             ByVal DSubCode As String,
                                                                             ByVal DRefType As String,
                                                                             ByVal DCOSTCODE As String,
                                                                             ByVal DItemCode As String,
                                                                             ByVal DLedgerCode As String,
                                                                             ByVal DSubLedgerCode As String,
                                                                             ByVal DLedgerName As String,
                                                                             ByVal DDepartment As String,
                                                                             ByVal DProspectID As String,
                                                                             ByVal DJobOrder As String,
                                                                             ByVal DGrpDetName As String,
                                                                             ByVal vDGroupId As String,
                                                                             ByVal vDDetailID As String,
                                                                             ByVal vDMainRefCode As String,
                                                                             ByVal DGst As String,
                                                                             ByVal DGstRate As Double,
                                                                             ByVal DQuantity As Double,
                                                                             ByVal DUnitMs As String,
                                                                             ByVal DExchangeRate As Double,
                                                                             ByVal DTaxBase As Double,
                                                                             ByVal DOriginalCurrency As String,
                                                                             ByVal DExchangePL As Double,
                                                                             ByVal DUnitOriginal As Double,
                                                                             ByVal DUnitBase As Double,
                                                                             ByVal DGstOriginal As Double,
                                                                             ByVal DGstBase As Double,
                                                                             ByVal DValueOriginal As Double,
                                                                             ByVal DValueBase As Double,
                                                                             ByVal DAppliedOriginal As Double,
                                                                             ByVal DAppliedBase As Double,
                                                                             ByVal DDescription As String,
                                                                             ByVal vDSubTaxCode As String,
                                                                             ByVal vDsubUnitOriginal As Double,
                                                                             ByVal vDsubValueOriginal As Double,
                                                                             ByVal vDSubGSTOriginal As Double,
                                                                             ByVal vDSubUnitBase As Double,
                                                                             ByVal vDsubValueBase As Double,
                                                                             ByVal vDsubGSTBase As Double,
                                                                             ByVal vDSubGstRate As Double,
                                                                             ByVal vDsubTaxBase As Double,
                                                                             ByVal vDSubType As String,
                                                                             ByVal DContactType As String,
                                                                             ByVal DCustCode As String,
                                                                             ByVal vSTAFFID As String,
                                                                             ByVal vEntryDate As Date,
                                                                             ByVal vLastAddEdit As Date,
                                                                             ByVal vLastAddEditStaff As String,
                                                                             ByVal DCode As Double) As Boolean

        InsertDetail = False

        If DVoucherNumber = "" Then Exit Function

        Dim conn As New SqlConnection(vpConnStr)

        Try
            Dim strSql As String = " UPDATE m02PayvDet SET " &
                                    " VoucherNumber =@txtDVoucherNumber, " &
                                    " SubCode =@txtDSubCode," &
                                    " RefType =@txtDRefType, " &
                                    " CostCode =@txtDCOSTCODE  ," &
                                    " ItemCode =@txtDItemCode  ," &
                                    " LedgerCode=@txtDLedgerCode , " &
                                    " SubLedgerCode=@txtDSubLedgerCode , " &
                                    " LedgerName=@txtDLedgerName , " &
                                    " Department =@txtDDepartment  ," &
                                    " ProspectID =@txtDProspectID  ," &
                                    " JobOrder =@txtDJobOrder  ," &
                                    " GrpDetName =@txtDGrpDetName  ," &
                                    " GroupId=@vDGroupId ," &
                                    " DetailID=@vDDetailID ," &
                                    " MainRefCode =@vDMainRefCode  ," &
                                    " Gst=@txtDGst , " &
                                    " GstRate=@txtDGstRate , " &
                                    " Quantity=@txtDQuantity , " &
                                    " UnitMs =@txtDUnitMs, " &
                                    " ExchangeRate=@txtDExchangeRate , " &
                                    " TaxBase =@txtDTaxBase, " &
                                    " Currency=@txtDOriginalCurrency , " &
                                    " ExchangePL=@txtDExchangePL , " &
                                    " UnitOriginal=@txtDUnitOriginal , " &
                                    " UnitBase=@txtDUnitBase , " &
                                    " GstOriginal=@txtDGstOriginal , " &
                                    " GstBase=@txtDGstBase , " &
                                    " ValueOriginal=@txtDValueOriginal , " &
                                    " ValueBase =@txtDValueBase, " &
                                    " AppliedOriginal =@txtDAppliedOriginal, " &
                                    " AppliedBase=@txtDAppliedBase , " &
                                    " Description =@txtDDescription, " &
                                    " SubTaxCode =@vDSubTaxCode ," &
                                    " SubUnitOriginal =@vDsubUnitOriginal  ," &
                                    " SubValueOriginal =@vDsubValueOriginal ," &
                                    " SubGSTOriginal  =@vDSubGSTOriginal ," &
                                    " SubUnitBase  =@vDSubUnitBase," &
                                    " subValueBase  =@vDsubValueBase ," &
                                    " subGSTBase  =@vDsubGSTBase ," &
                                    " SubGstRate  =@vDSubGstRate ," &
                                    " SubTaxBase  =@vDsubTaxBase ," &
                                    " SubType  =@vDSubType ," &
                                    " STAFFID  =@vSTAFFID ," &
                                    " EntryDate  =@vEntryDate ," &
                                    " LastAddEdit  =@vLastAddEdit," &
                                    " LastAddEditStaff  =@vLastAddEditStaff ," &
                                    " ContactType=@txtDContactType, " &
                                    " CustCode=@txtDCustCode " &
                                    " WHERE Code =@Code "

            ' Establish Connection
            conn.Open()

            Dim dsFieldLength As DataSet = pGetTableFields("m02PayvDet", vpConnStr)

            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            ' Add Parameters
            cmdSql.Parameters.Add(New SqlParameter("@txtDVoucherNumber", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDRefType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDCOSTCODE", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDItemCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDLedgerName", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDDepartment", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDProspectID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDJobOrder", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGrpDetName", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vDGroupId", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vDDetailID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vDMainRefCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGst", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGstRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDQuantity", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDUnitMs", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDExchangeRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDTaxBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDOriginalCurrency", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDExchangePL", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDUnitOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDUnitBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGstOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGstBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDValueOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDValueBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDAppliedOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDAppliedBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDDescription", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vDSubTaxCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vDSubUnitOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDSubValueOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDSubGSTOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDSubUnitBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDSubValueBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDSubGSTBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDSubGstRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDSubTaxBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDSubType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDContactType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDCustCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vSTAFFID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vEntryDate", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@vLastAddEdit", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@vLastAddEditStaff", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal))

            ' Set Parameter 
            cmdSql.Parameters("@txtDVoucherNumber").Value = Strings.Left(DVoucherNumber, pGetFieldLength(dsFieldLength, "VoucherNumber"))
            cmdSql.Parameters("@txtDSubCode").Value = Strings.Left(DSubCode, pGetFieldLength(dsFieldLength, "SubCode"))
            cmdSql.Parameters("@txtDRefType").Value = Strings.Left(DRefType, pGetFieldLength(dsFieldLength, "RefType"))
            cmdSql.Parameters("@txtDCOSTCODE").Value = Strings.Left(DCOSTCODE, pGetFieldLength(dsFieldLength, "CostCode"))
            cmdSql.Parameters("@txtDItemCode").Value = Strings.Left(DItemCode, pGetFieldLength(dsFieldLength, "ItemCode"))
            cmdSql.Parameters("@txtDLedgerCode").Value = Strings.Left(DLedgerCode, pGetFieldLength(dsFieldLength, "LedgerCode"))
            cmdSql.Parameters("@txtDSubLedgerCode").Value = Strings.Left(DSubLedgerCode, pGetFieldLength(dsFieldLength, "SubLedgerCode"))
            cmdSql.Parameters("@txtDLedgerName").Value = Strings.Left(DLedgerName, pGetFieldLength(dsFieldLength, "LedgerName"))
            cmdSql.Parameters("@txtDDepartment").Value = Strings.Left(DDepartment, pGetFieldLength(dsFieldLength, "Department"))
            cmdSql.Parameters("@txtDProspectID").Value = Strings.Left(DProspectID, pGetFieldLength(dsFieldLength, "ProspectID"))
            cmdSql.Parameters("@txtDJobOrder").Value = Strings.Left(DJobOrder, pGetFieldLength(dsFieldLength, "JobOrder"))
            cmdSql.Parameters("@txtDGrpDetName").Value = Strings.Left(DGrpDetName, pGetFieldLength(dsFieldLength, "GrpDetName"))
            cmdSql.Parameters("@vDGroupId").Value = Strings.Left(cls00Regional.Nothing_toString(vDGroupId), pGetFieldLength(dsFieldLength, "GroupId"))
            cmdSql.Parameters("@vDDetailID").Value = Strings.Left(cls00Regional.Nothing_toString(vDDetailID), pGetFieldLength(dsFieldLength, "DetailID"))
            cmdSql.Parameters("@vDMainRefCode").Value = Strings.Left(cls00Regional.Nothing_toString(vDMainRefCode), pGetFieldLength(dsFieldLength, "MainRefCode"))
            cmdSql.Parameters("@txtDGst").Value = Strings.Left(DGst, pGetFieldLength(dsFieldLength, "Gst"))
            cmdSql.Parameters("@txtDGstRate").Value = DGstRate
            cmdSql.Parameters("@txtDQuantity").Value = DQuantity
            cmdSql.Parameters("@txtDUnitMs").Value = Strings.Left(DUnitMs, pGetFieldLength(dsFieldLength, "UnitMs"))
            cmdSql.Parameters("@txtDExchangeRate").Value = CDbl(Val(DExchangeRate))
            cmdSql.Parameters("@txtDTaxBase").Value = CDbl(Val(DTaxBase))
            cmdSql.Parameters("@txtDOriginalCurrency").Value = Strings.Left(DOriginalCurrency, pGetFieldLength(dsFieldLength, "Currency"))
            cmdSql.Parameters("@txtDExchangePL").Value = CDbl(Val(DExchangePL))
            cmdSql.Parameters("@txtDUnitOriginal").Value = CDbl(Val(DUnitOriginal))
            cmdSql.Parameters("@txtDUnitBase").Value = CDbl(Val(DUnitBase))
            cmdSql.Parameters("@txtDGstOriginal").Value = CDbl(Val(DGstOriginal))
            cmdSql.Parameters("@txtDGstBase").Value = CDbl(Val(DGstBase))
            cmdSql.Parameters("@txtDValueOriginal").Value = CDbl(Val(DValueOriginal))
            cmdSql.Parameters("@txtDValueBase").Value = CDbl(Val(DValueBase))
            cmdSql.Parameters("@txtDAppliedOriginal").Value = CDbl(Val(DAppliedOriginal))
            cmdSql.Parameters("@txtDAppliedBase").Value = CDbl(Val(DAppliedBase))
            cmdSql.Parameters("@txtDDescription").Value = Strings.Left(DDescription, pGetFieldLength(dsFieldLength, "Description"))
            cmdSql.Parameters("@vDSubTaxCode").Value = Strings.Left(cls00Regional.Nothing_toString(vDSubTaxCode), pGetFieldLength(dsFieldLength, "SubTaxCode"))
            cmdSql.Parameters("@vDSubUnitOriginal").Value = CDbl(Val(cls00Regional.Nothing_toString(vDsubUnitOriginal)))
            cmdSql.Parameters("@vDsubValueOriginal").Value = CDbl(Val(cls00Regional.Nothing_toString(vDsubValueOriginal)))
            cmdSql.Parameters("@vDSubGSTOriginal").Value = CDbl(Val(cls00Regional.Nothing_toString(vDSubGSTOriginal)))
            cmdSql.Parameters("@vDSubUnitBase").Value = CDbl(Val(cls00Regional.Nothing_toString(vDSubUnitBase)))
            cmdSql.Parameters("@vDsubValueBase").Value = CDbl(Val(cls00Regional.Nothing_toString(vDsubValueBase)))
            cmdSql.Parameters("@vDsubGSTBase").Value = CDbl(Val(cls00Regional.Nothing_toString(vDsubGSTBase)))
            cmdSql.Parameters("@vDSubGstRate").Value = CDbl(Val(cls00Regional.Nothing_toString(vDSubGstRate)))
            cmdSql.Parameters("@vDsubTaxBase").Value = CDbl(Val(cls00Regional.Nothing_toString(vDsubTaxBase)))
            cmdSql.Parameters("@vDSubType").Value = Strings.Left(cls00Regional.Nothing_toString(vDSubType), pGetFieldLength(dsFieldLength, "SubType"))
            cmdSql.Parameters("@txtDContactType").Value = Strings.Left(DContactType, pGetFieldLength(dsFieldLength, "ContactType"))
            cmdSql.Parameters("@txtDCustCode").Value = Strings.Left(DCustCode, pGetFieldLength(dsFieldLength, "CustCode"))
            cmdSql.Parameters("@vSTAFFID").Value = Strings.Left(cls00Regional.Nothing_toString(vpStaffId), pGetFieldLength(dsFieldLength, "STAFFID"))
            cmdSql.Parameters("@vEntryDate").Value = vEntryDate
            cmdSql.Parameters("@vLastAddEdit").Value = vLastAddEdit
            cmdSql.Parameters("@vLastAddEditstaff").Value = vLastAddEditStaff
            cmdSql.Parameters("@Code").Value = DCode

            ' Execute Query
            cmdSql.ExecuteNonQuery()
            InsertDetail = True
        Catch ex As Exception
            Throw ex
        Finally
            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        End Try
    End Function

#End Region

    Public Function IsReversable(ByVal code As Decimal, ByVal isPrompt As Boolean) As Boolean
        IsReversable = False

        Dim voucherNumber As String = ""
        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT PostStatus, GlStatus, VoucherNumber, CalendarPeriod FROM m02Payv WHERE Code=" & code)
            If RowCount(dsTmp) > 0 Then

                voucherNumber = GetDsValue(dsTmp, "VoucherNumber")
                If GetDsValue(dsTmp, "GlStatus") = "G" Then
                    If isPrompt Then MsgBox("GL Status for " & voucherNumber & " Is G!")
                    Exit Function
                End If

                If Not GetDsValue(dsTmp, "PostStatus").Equals("P") Then
                    If isPrompt Then MsgBox("Post Status Status for " & voucherNumber & " Is not P!")
                    Exit Function
                End If

                If cls00Regional.Period_PVLOCKE(GetDsValue(dsTmp, "CalendarPeriod")) = "Y" Then
                    If isPrompt Then MsgBox("This Calendar Period is LOCKED for AMEND!")
                    Exit Function
                End If

            End If
        End Using

        IsReversable = True
    End Function

    Public Function IsUpdatable(ByVal payvDate As Date, ByVal isPrompt As Boolean) As Boolean
        IsUpdatable = False

        If cls00Regional.Period_PVLOCK(cls00Regional.Period_Calendar(payvDate)) = "Y" Then
            If isPrompt Then MsgBox("This Calendar Period is LOCKED for AMEND!")
            Exit Function
        End If

        IsUpdatable = True
    End Function

End Class
