Option Explicit On

Imports System.Data.SqlClient
Imports ZLibrary
Imports ZLibrary.mGlobal
Imports ZSelection
Imports Z02Sales
Imports Z05BD
Imports System.Windows.Forms
Imports System.Drawing
Imports System.Text
Imports System.Web.Script.Serialization

Public Class z02Recv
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

    Public Sub Update_RECV(ByVal pDsHeader As DataSet, ByVal pDsDetail As DataSet, ByVal pAction As String, ByVal I As Integer)
        Try
            Update_RECV(pDsHeader, pDsDetail, pAction, I, True)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub Update_RECV(ByVal pDsHeader As DataSet, ByVal pDsDetail As DataSet, ByVal pAction As String, ByVal I As Integer, ByVal pPrompt As Boolean)
        Try
            Dim vModuleX As String = ""
            With pDsDetail
                Select Case .Tables(0).Rows(I)!SubCode.ToString

                    Case "AGFN", "AGDL", "AGSL"
                        If Val(GetDsValue(pDsDetail, "RefSQLID", I)) <> 0 Then
                            cls05HAG.HPAG_FINCODEALER_CommPaid(GetDsValue(pDsDetail, "RefSQLID", I))
                        End If

                        Call cls05HAG.VHP01_HPAGTran01_UPDATE(GetDsValue(pDsDetail, "RefType", I), "R", GetDsValue(pDsDetail, "VoucherNumber", I), CDate(GetDsValue(pDsHeader, "ReceiptDate")),
                                   Val(GetDsValue(pDsDetail, "ValueBase", I)), Val(GetDsValue(pDsDetail, "GSTBase", I)), GetDsValue(pDsHeader, "Cheque"), CDate(GetDsValue(pDsHeader, "ChequeDate")), Left(GetDsValue(pDsDetail, "Description", I), 500), "RV", pAction, GetDsValue(pDsDetail, "SubCode", I),
                                   IIf(IsDate(GetDsValue(pDsHeader, "EntryDate")) = False, CDate(GetDsValue(pDsHeader, "ReceiptDate")), CDate(GetDsValue(pDsHeader, "EntryDate"))), GetDsValue(pDsDetail, "SubCode", I), GetDsValue(pDsDetail, "ITEMCODE", I), GetDsValue(pDsDetail, "ITEMSUBCODE", I), GetDsValue(pDsHeader, "CustomerCodeAcc"), GetDsValue(pDsHeader, "ReceiptFromAcc"), GetDsValue(pDsHeader, "CheqRtrnSourceID"))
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
                                cls00Connection.UpdateDataZW("update hpagmast01 set LoanRecvDate=null,LoanRecvChqDate=null where HP_AC='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "'")
                            End If
                            If Val(GetDsValue(vDsHPAGMast, "LoanAmtPaid")) = 0 Or GetDsValue(vDsHPAGMast, "LoanAmtRecv") = "" Then
                                cls00Connection.UpdateDataZW("update hpagmast01 set LoanPaidDate=null,LoanPaidChqDate=null where HP_AC='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "'")
                            End If
                            vDsHPAGMast.Clear()
                            vDsHPAGMast.Dispose()
                        End If
                    Case "ARIN"
                        Call cls02Sales.Sales_RecalculateHeader_Recv_Jrnv(.Tables(0).Rows(I)!RefType.ToString)
                        If GetDsValue(pDsDetail, "RefType", I).Trim <> "" Then
                            If cls21Hire.isConsolidateInvoiceInvoiceBy = True Then
                                Dim dsHire As New DataSet
                                dsHire = cls00Connection.getDataSet("select * from m02SalesDet where VoucherNumber=N'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "'")
                                If RowCount(dsHire) > 0 Then
                                    Dim ReferenceYour As String = GetDsValue(dsHire, "MainRefCode")
                                    If ReferenceYour.Trim <> "" Then
                                        dsHire = cls00Connection.getDataSet("select * from m21Hire where HireAgmt=N'" & cls00Regional.String_Filter(ReferenceYour) & "'")
                                        If RowCount(dsHire) > 0 Then
                                            Dim Reminder1stDt, Reminder2ndDt, RepoDt As String
                                            If IsDate(GetDsValue(dsHire, "Reminder1stDt")) Then
                                                Reminder1stDt = "convert(datetime,'" & CDate(GetDsValue(dsHire, "Reminder1stDt")).ToString("dd/MM/yyyy HH:mm") & "',103)"
                                            Else
                                                Reminder1stDt = "null"
                                            End If
                                            If IsDate(GetDsValue(dsHire, "Reminder2ndDt")) Then
                                                Reminder2ndDt = "convert(datetime,'" & CDate(GetDsValue(dsHire, "Reminder2ndDt")).ToString("dd/MM/yyyy HH:mm") & "',103)"
                                            Else
                                                Reminder2ndDt = "null"
                                            End If
                                            If IsDate(GetDsValue(dsHire, "RepoDt")) Then
                                                RepoDt = "convert(datetime,'" & CDate(GetDsValue(dsHire, "RepoDt")).ToString("dd/MM/yyyy HH:mm") & "',103)"
                                            Else
                                                RepoDt = "null"
                                            End If
                                            cls00Connection.UpdateData("update m02RecvDet set Reminder1stDt=" & Reminder1stDt & ", Reminder2ndDt=" & Reminder2ndDt & ", RepoDt=" & RepoDt & " where code=" & Val(GetDsValue(pDsDetail, "code", I)))
                                            cls00Connection.UpdateData("update m21Hire set  Reminder1stDt=null, Reminder2ndDt=null, RepoDt=null where HireAgmt=N'" & cls00Regional.String_Filter(ReferenceYour) & "'")
                                        End If
                                    End If
                                End If
                                dsHire.Clear()
                                dsHire.Dispose()
                            Else
                                Dim dsHire As New DataSet
                                dsHire = cls00Connection.getDataSet("select * from m02Sales where VoucherNumber=N'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "'")
                                If RowCount(dsHire) > 0 Then
                                    Dim ReferenceYour As String = GetDsValue(dsHire, "ReferenceYour")
                                    If ReferenceYour.Trim <> "" Then
                                        dsHire = cls00Connection.getDataSet("select * from m21Hire where HireAgmt=N'" & cls00Regional.String_Filter(ReferenceYour) & "'")
                                        If RowCount(dsHire) > 0 Then
                                            Dim Reminder1stDt, Reminder2ndDt, RepoDt As String
                                            If IsDate(GetDsValue(dsHire, "Reminder1stDt")) Then
                                                Reminder1stDt = "convert(datetime,'" & CDate(GetDsValue(dsHire, "Reminder1stDt")).ToString("dd/MM/yyyy HH:mm") & "',103)"
                                            Else
                                                Reminder1stDt = "null"
                                            End If
                                            If IsDate(GetDsValue(dsHire, "Reminder2ndDt")) Then
                                                Reminder2ndDt = "convert(datetime,'" & CDate(GetDsValue(dsHire, "Reminder2ndDt")).ToString("dd/MM/yyyy HH:mm") & "',103)"
                                            Else
                                                Reminder2ndDt = "null"
                                            End If
                                            If IsDate(GetDsValue(dsHire, "RepoDt")) Then
                                                RepoDt = "convert(datetime,'" & CDate(GetDsValue(dsHire, "RepoDt")).ToString("dd/MM/yyyy HH:mm") & "',103)"
                                            Else
                                                RepoDt = "null"
                                            End If
                                            cls00Connection.UpdateData("update m02RecvDet set Reminder1stDt=" & Reminder1stDt & ", Reminder2ndDt=" & Reminder2ndDt & ", RepoDt=" & RepoDt & " where code=" & Val(GetDsValue(pDsDetail, "code", I)))
                                            cls00Connection.UpdateData("update m21Hire set  Reminder1stDt=null, Reminder2ndDt=null, RepoDt=null,FinalNoticeDt=null, TerminationNoticeDt=null where HireAgmt=N'" & cls00Regional.String_Filter(ReferenceYour) & "'")
                                        End If
                                    End If
                                End If
                                dsHire.Clear()
                                dsHire.Dispose()
                            End If

                            If GSAccrualBasic Then
                                Using Ds = cls00Connection.getDataSet("select * from m02Sales A where VoucherNumber=N'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) &
                                                                               "' and DocuID <> ''  and DocuType in ( 'FLIN' , 'FLOT' )  ")
                                    If RowCount(Ds) > 0 Then
                                        Select Case GetDsValue(Ds, "DocuType")
                                            Case "FLIN"
                                                cls05FT.pRecalculateFlIN_By_SubClass(GetDsValue(Ds, "DocuID"))
                                            Case "FLOT"
                                                cls05FT.pRecalculateFlOT_By_SubClass(GetDsValue(Ds, "DocuID"))
                                        End Select

                                    End If
                                End Using
                            End If

                            Select Case GetDsValue(pDsDetail, "ItemSubCode", I).ToUpper
                                Case "AGFC"
                                    Call cls05HAG.m05HAG_UpdateCommPaid(GetDsValue(pDsDetail, "RefType", I))
                            End Select
                        End If

                        Using dsDepo As DataSet = cls00Connection.getDataSet("WITH DebitNote as (Select A.CustCode,B.LedgerCode,B.SubLedgerCode from m02sales A inner join m02SalesDet B ON A.VoucherNumber = B.VoucherNumber Where A.VoucherNumber = '" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "' AND A.DOCTYPE = 'ARDN')
                                                                              Select DepositNo from m02Deposit depo  INNER JOIN DebitNote On depo.CustCode =DebitNote.CustCode AND depo.Ledger = DebitNote.LedgerCode And depo.SubLedger = DebitNote.SubLedgerCode")
                            If RowCount(dsDepo) > 0 Then
                                If Val(GetDsValue(pDsDetail, "AppliedBase", I)) >= 0 And Val(GetDsValue(pDsDetail, "AppliedOriginal", I)) >= 0 Then
                                    Call cls02Deposit.m02DepositTrans_DEPO_Update(pAction, GetDsValue(dsDepo, "DepositNo"), "RECV", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "ReceiptDate"), GetDsValue(pDsDetail, "Description", I), Val(GetDsValue(pDsDetail, "AppliedBase", I)), Val(GetDsValue(pDsDetail, "AppliedOriginal", I)), 0, 0, GetDsValue(pDsDetail, "Currency", I), Val(GetDsValue(pDsDetail, "Code", I)))
                                Else
                                    Call cls02Deposit.m02DepositTrans_DEPO_Update(pAction, GetDsValue(dsDepo, "DepositNo"), "RECV", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "ReceiptDate"), GetDsValue(pDsDetail, "Description", I), 0, 0, -1 * Val(GetDsValue(pDsDetail, "AppliedBase", I)), -1 * Val(GetDsValue(pDsDetail, "AppliedOriginal", I)), GetDsValue(pDsDetail, "Currency", I), Val(GetDsValue(pDsDetail, "Code", I)))
                                End If
                            End If
                        End Using
                        Call cls33IEats.pUpdateTkContractPaidAmount(GetDsValue(pDsDetail, "RefType", I))
                    Case "APCN"
                        If pAction = "U" Then
                            Call pGenerateARCNJournal(Val(GetDsValue(pDsDetail, "CODE", I)))
                        ElseIf pAction = "R" Then
                            Call pReverseARCNJournal(GetDsValue(pDsDetail, "VoucherNumber", I), Val(GetDsValue(pDsDetail, "CODE", I)))
                        End If
                    Case "LUMS"
                        If vpMod05130 Then
                            If GetDsValue(pDsHeader, "DocuType") = "RECV" AndAlso GetDsValue(pDsHeader, "DocuSubType") = "RETURN-CHEQUE" Then
                                If pAction.ToUpper = "U" Then
                                    cls05LU.Accrual_ReturnRecvUpdate(GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsDetail, "AppliedBase", I), GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsDetail, "ItemSubCode", I), CDate(GetDsValue(pDsHeader, "ReceiptDate")), GetDsValue(pDsDetail, "Description", I), Val(GetDsValue(pDsHeader, "Code")), Val(GetDsValue(pDsDetail, "Code", I)), GetDsValue(pDsHeader, "DocuID"))
                                Else
                                    cls05LU.Accrual_RecvReverse(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsDetail, "ItemSubCode", I), CDate(GetDsValue(pDsHeader, "ReceiptDate")), Val(GetDsValue(pDsDetail, "Code", I)))
                                End If
                            Else
                                If pAction.ToUpper = "U" Then
                                    cls05LU.Accrual_RecvUpdate(GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsDetail, "AppliedBase", I), GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsDetail, "ItemSubCode", I), CDate(GetDsValue(pDsHeader, "ReceiptDate")), GetDsValue(pDsDetail, "Description", I), Val(GetDsValue(pDsHeader, "Code")), Val(GetDsValue(pDsDetail, "Code", I)))
                                Else
                                    cls05LU.Accrual_RecvReverse(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsDetail, "ItemSubCode", I), CDate(GetDsValue(pDsHeader, "ReceiptDate")), Val(GetDsValue(pDsDetail, "Code", I)))
                                End If
                            End If
                        Else
                            Call cls05LU.pLumsUpdateReverse(pDsHeader, pDsDetail, pAction, I)
                            Call cls05LU.pRecalculate_LUMS_New(GetDsValue(pDsDetail, "RefType", I))
                            Call cls05LU.pDueDate(GetDsValue(pDsDetail, "RefType", I), "RECV")
                            Call pAddAppsNotification(cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)), pDsDetail, pDsHeader, pAction, "LUMS")
                        End If
                    Case "LWCS", "STCS"
                        Call cls08Law.CaseDisb_LWCS(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "CostCode", I), Val(GetDsValue(pDsDetail, "Quantity", I)), Val(GetDsValue(pDsDetail, "ValueBase", I)), "RECV", pAction)
                    Case "LWCL", "STCL"
                        Call cls08Law.Case_Header("RECV", GetDsValue(pDsDetail, "RefType", I), Val(GetDsValue(pDsDetail, "ValueBase", I)), pAction)
                    Case "VEPU"
                        Call cls05ZWheels.VHP01_HPVPTS01_UPDATE(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "subcode", I), "P", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "ReceiptDate"), -Val(GetDsValue(pDsDetail, "AppliedBase", I)), GetDsValue(pDsHeader, "Cheque"), GetDsValue(pDsHeader, "ChequeDate"), GetDsValue(pDsDetail, "Description", I), "ZA", pAction, "RECV", IIf(GetDsValue(pDsHeader, "EntryDate") = "", GetDsValue(pDsHeader, "ReceiptDate"), GetDsValue(pDsHeader, "EntryDate")), -Val(GetDsValue(pDsDetail, "AppliedOriginal", I)), GetDsValue(pDsDetail, "currency", I), GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsHeader, "ReceiptFrom")) 'ValueBase ->AppliedBase ValueOriginal->AppliedOriginal  '[CHENGWENKAI]ST201305-120 1012 25052013
                        Call cls05VT.pRecalculateStockMaster(GetDsValue(pDsDetail, "RefType", I))
                    Case "VEIS"
                        If Trim(GetDsValue(pDsDetail, "RefType", I)).StartsWith("ZWSA:") = False Then
                            Call cls05ZWheels.VHP01_HPVIDT01_UPDATE(GetDsValue(pDsDetail, "RefType", I), "S", GetDsValue(pDsDetail, "VoucherNumber", I), GetDsValue(pDsHeader, "ReceiptDate"), Val(GetDsValue(pDsDetail, "ValueBase", I)), Val(GetDsValue(pDsDetail, "GSTBase", I)), GetDsValue(pDsDetail, "Description", I), "ZA", GetDsValue(pDsDetail, "SubCode", I), GetDsValue(pDsDetail, "ItemCode", I), pAction, "ARIN", IIf(IsDate(GetDsValue(pDsHeader, "EntryDate")) = False, CDate(GetDsValue(pDsHeader, "ReceiptDate")), GetDsValue(pDsHeader, "EntryDate")), oAmount:=Val(GetDsValue(pDsDetail, "ValueOriginal", I)), oGSTAmt:=Val(GetDsValue(pDsDetail, "GSTOriginal", I)))
                        End If
                    Case "VECM"
                        If GSPostBrokerCommFromPR = True And GetDsValue(pDsDetail, "ItemCode", I).ToUpper = "BRCOMM" And GetDsValue(pDsDetail, "RefType", I).Trim <> "" And GetDsValue(pDsDetail, "subtype", I).Trim <> "" Then
                            Call cls05VT.pUpdateVSBroker(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "SubType", I), Val(GetDsValue(pDsDetail, "ValueBase", I)), pPrompt)
                        End If
                        If GetDsValue(pDsDetail, "ItemCode", I).Trim = "BRCOMM" Or GetDsValue(pDsDetail, "ItemCode", I).Trim = "SALESCOM" Or GetDsValue(pDsDetail, "ItemCode", I).Trim = "PURCOM" Then
                            Call cls05ZWheels.VHP01_HPVCMM01_UPDATE(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "subcode", I), GetDsValue(pDsDetail, "SubType", I), Strings.Left(GetDsValue(pDsDetail, "ItemCode", I), 1), Val(GetDsValue(pDsDetail, "ValueBase", I)), Val(GetDsValue(pDsDetail, "ValueBase", I)), CDate(GetDsValue(pDsHeader, "ReceiptDate")), GetDsValue(pDsHeader, "Cheque"), "ZA", "RECV", GetDsValue(pDsHeader, "VoucherNumber"), pAction, GetDsValue(pDsDetail, "ITEMSUBCODE", I), GetDsValue(pDsDetail, "Description", I), Val(GetDsValue(pDsDetail, "RefSQLID", I)), Val(GetDsValue(pDsDetail, "Code", I)))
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
                            Call cls05ZWheels.VHP01_HPVCMM01_UPDATE(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "subcode", I), GetDsValue(pDsDetail, "SubType", I), Type, Val(GetDsValue(pDsDetail, "ValueBase", I)), Val(GetDsValue(pDsDetail, "ValueBase", I)), CDate(GetDsValue(pDsHeader, "ReceiptDate")), GetDsValue(pDsHeader, "Cheque"), "ZA", "RECV", GetDsValue(pDsHeader, "VoucherNumber"), pAction, GetDsValue(pDsDetail, "ITEMSUBCODE", I), GetDsValue(pDsDetail, "Description", I), Val(GetDsValue(pDsDetail, "RefSQLID", I)), Val(GetDsValue(pDsDetail, "Code", I)))
                            Call cls05ZWheels.VHP01_HPVECM_COMMISSION(GetDsValue(pDsDetail, "RefType", I), "")
                        Else
                            Call cls05ZWheels.VHP01_HPVCMM01_UPDATE(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "subcode", I), GetDsValue(pDsDetail, "SubType", I), "S", Val(GetDsValue(pDsDetail, "ValueBase", I)), -Val(GetDsValue(pDsDetail, "ValueBase", I)), CDate(GetDsValue(pDsHeader, "ReceiptDate")), GetDsValue(pDsHeader, "Cheque"), "ZA", "RECV", GetDsValue(pDsHeader, "VoucherNumber"), pAction, GetDsValue(pDsDetail, "ITEMSUBCODE", I), GetDsValue(pDsDetail, "Description", I)) '[CHENGWENKAI]ST201305-132 1616 27052013 TTL_PAID change to negative value
                        End If
                    Case "VESL"
                        Call cls05ZWheels.VHP01_HPVPTS01_UPDATE(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "subcode", I), "R", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "ReceiptDate"), Val(GetDsValue(pDsDetail, "AppliedBase", I)), GetDsValue(pDsHeader, "Cheque"), GetDsValue(pDsHeader, "ChequeDate"), GetDsValue(pDsDetail, "Description", I), "ZA", pAction, "RECV", IIf(GetDsValue(pDsHeader, "EntryDate") = "", GetDsValue(pDsHeader, "ReceiptDate"), GetDsValue(pDsHeader, "EntryDate")), Val(GetDsValue(pDsDetail, "AppliedOriginal", I)), GetDsValue(pDsDetail, "currency", I), GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsHeader, "ReceiptFrom")) 'ValueBase ->AppliedBase ValueOriginal->AppliedOriginal  '[CHENGWENKAI]ST201305-120 1012 25052013
                        Call cls05VT.pRecalculateStockMaster_4SalesAgreement(GetDsValue(pDsDetail, "RefType", I))
                    Case "VEST"
                        If GetDsValue(pDsDetail, "subtype", I).ToUpper = "BRCS" Then
                            Call cls05ZWheels.VHP01_HPVPCOS01_Update(GetDsValue(pDsDetail, "RefType", I), -Val(GetDsValue(pDsDetail, "ValueBase", I)), GetDsValue(pDsDetail, "Gst", I), -Val(GetDsValue(pDsDetail, "GSTBase", I)), GetDsValue(pDsDetail, "VoucherNumber", I), "", "RECV", pAction, "ZA", GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsDetail, "Description", I), GetDsValue(pDsHeader, "CustomerCodeAcc"), GetDsValue(pDsHeader, "Cheque"))
                        ElseIf GetDsValue(pDsDetail, "subtype", I).ToUpper = "OTIC" Then
                            Call cls05ZWheels.VHP01_HPVPCOS01_Update(GetDsValue(pDsDetail, "RefType", I), Val(GetDsValue(pDsDetail, "ValueBase", I)), GetDsValue(pDsDetail, "Gst", I), Val(GetDsValue(pDsDetail, "GSTBase", I)), GetDsValue(pDsDetail, "VoucherNumber", I), "MISC", "RECV", pAction, "ZA", GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsDetail, "Description", I), GetDsValue(pDsHeader, "CustomerCodeAcc"), GetDsValue(pDsHeader, "Cheque"))
                        Else
                            Call cls05ZWheels.VHP01_HPVCOS01_UPDATE(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsHeader, "CustomerCodeAcc"), GetDsValue(pDsHeader, "ReceiptfromAcc"), GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "ReceiptDate"), GetDsValue(pDsDetail, "Description", I), GetDsValue(pDsDetail, "Description2", I) & "", GetDsValue(pDsDetail, "Comments", I), Val(GetDsValue(pDsDetail, "ValueBase", I)), GetDsValue(pDsDetail, "Gst", I), Val(GetDsValue(pDsDetail, "GSTBase", I)), GetDsValue(pDsHeader, "Cheque"), IIf(GetDsValue(pDsHeader, "EntryDate") = "", GetDsValue(pDsHeader, "ReceiptDate"), GetDsValue(pDsHeader, "EntryDate")), "ZA", "RECV", pAction, GetDsValue(pDsDetail, "Code", I))
                        End If
                    Case "VEFL"
                        Call cls05ZWheels.VHP01_HPINVT01_RECAL_FLOORINTEREST(GetDsValue(pDsDetail, "RefType", I))
                    Case "FLIN", "FLOT" 'Call cls05FT.VHP01_HPFLTS01_UPDATE(GetDsValue(pDsDetail, "RefType", I), "R", GetDsValue(pDsDetail, "VoucherNumber", I), CDate(GetDsValue(pDsHeader, "ReceiptDate")), Val(GetDsValue(pDsDetail, "ValueBase", I)), Val(GetDsValue(pDsDetail, "GSTBase", I)), GetDsValue(pDsHeader, "Cheque"), CDate(GetDsValue(pDsHeader, "ChequeDate")), Left(GetDsValue(pDsDetail, "Description", I), 500), "ZA", pAction, "RECV", IIf(IsDate(GetDsValue(pDsHeader, "EntryDate")) = False, CDate(GetDsValue(pDsHeader, "ReceiptDate")), GetDsValue(pDsHeader, "EntryDate")), GetDsValue(pDsDetail, "SubCode", I), GetDsValue(pDsDetail, "ITEMCODE", I), GetDsValue(pDsDetail, "ITEMSUBCODE", I), GetDsValue(pDsHeader, "CustomerCodeAcc"), GetDsValue(pDsHeader, "ReceiptFromAcc"))
                        Call cls05FT.VHP01_HPFLTS01_UPDATE(GetDsValue(pDsDetail, "RefType", I), "R", GetDsValue(pDsDetail, "VoucherNumber", I), CDate(GetDsValue(pDsHeader, "ReceiptDate")), GetDsValue(pDsHeader, "CalendarPeriod"),
                                    Val(GetDsValue(pDsDetail, "ValueBase", I)), Val(GetDsValue(pDsDetail, "GSTBase", I)), GetDsValue(pDsHeader, "Cheque"),
                                    CDate(GetDsValue(pDsHeader, "ChequeDate")), Left(GetDsValue(pDsDetail, "Description", I), 500), "ZA", pAction, "RECV",
                                    IIf(IsDate(GetDsValue(pDsHeader, "EntryDate")) = False, CDate(GetDsValue(pDsHeader, "ReceiptDate")), CDate(GetDsValue(pDsHeader, "EntryDate"))),
                                    GetDsValue(pDsDetail, "SubCode", I), GetDsValue(pDsDetail, "ITEMCODE", I), GetDsValue(pDsDetail, "ITEMSUBCODE", I), GetDsValue(pDsHeader, "CustomerCodeAcc"),
                                    GetDsValue(pDsHeader, "ReceiptFromAcc"), GetDsValue(pDsDetail, "Ext"), GetDsValue(pDsDetail, "RefDoc", I),
                                                           GetDsValue(pDsDetail, "FlrTransDateFrom", I), GetDsValue(pDsDetail, "FlrTransDateTo", I)) '[CHRISTIAN] 20130402 ST201304-000020
                        Call cls05FT.HPFLOT01_UPDATE(pAction, pDsHeader, pDsDetail, I, "RECV")
                        If GSINcludeFloorInCostToVest AndAlso cls05FT.pGetIncludeToVEST(GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsDetail, "SubCode", I), GetDsValue(pDsDetail, "ItemSubCode", I)) Then
                            If GetDsValue(pDsDetail, "ITEMSUBCODE", I) = "FLIN-OTHER-COST" Then
                                Call cls05FT.VHP01_HPVCOS81_UPDATE(pAction, pDsHeader, pDsDetail, I, "RECV")
                            End If
                        End If
                        If GetDsValue(pDsDetail, "SUBCODE", I) = "FLOT" Then Call cls05FT.pRecalculateFlOT_By_SubClass(GetDsValue(pDsDetail, "RefType", I))
                        If GetDsValue(pDsDetail, "SUBCODE", I) = "FLIN" Then Call cls05FT.pRecalculateFlIN_By_SubClass(GetDsValue(pDsDetail, "RefType", I))
                        If GetDsValue(pDsDetail, "SUBCODE", I) = "FLIN" Then Call cls05FT.FLIN_EXT(GetDsValue(pDsDetail, "RefType", I))
                        If GetDsValue(pDsDetail, "SUBCODE", I) = "FLIN" Then Call cls05VT.UpdateFloorStockDate(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "FlrTransDateFrom", I), GetDsValue(pDsDetail, "FlrTransDateTo", I)) '[jiancheng] 20130403 ST201304-016
                        If GetDsValue(pDsDetail, "SUBCODE", I) = "FLIN" Then Call cls05FT.UpdateFloorStockInterest(GetDsValue(pDsDetail, "RefType", I)) '[jiancheng] 20130409 ST201304-061
                    Case "MIIN"
                        Call cls05MI.VHP01_HPDORP01_UPDATE(GetDsValue(pDsHeader, "Cheque"), GetDsValue(pDsHeader, "ChequeDate"), GetDsValue(pDsHeader, "CalendarPeriod"), Val(GetDsValue(pDsDetail, "AppliedBase", I)), "MIIN", GetDsValue(pDsDetail, "CostCode", I), GetDsValue(pDsHeader, "ReceiptFrom"), GetDsValue(pDsDetail, "ItemCode", I), vpStaffId, "ZA", "RECV", GetDsValue(pDsDetail, "VoucherNumber"), GetDsValue(pDsDetail, "RefType", I), "", "R", pAction)
                        Call pAddAppsNotification(cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)), pDsDetail, pDsHeader, pAction, "MIIN")
                    Case "MIPR"
                        Call cls05MI.VHP01_HPPRRP01_UPDATE(GetDsValue(pDsHeader, "Cheque"), GetDsValue(pDsHeader, "ChequeDate"), GetDsValue(pDsHeader, "CalendarPeriod"), Val(GetDsValue(pDsDetail, "AppliedBase", I)), "MIPR", GetDsValue(pDsDetail, "CostCode", I), GetDsValue(pDsHeader, "ReceiptFrom"), GetDsValue(pDsDetail, "ItemCode", I), vpStaffId, "ZA", "RECV", GetDsValue(pDsDetail, "VoucherNumber"), GetDsValue(pDsDetail, "RefType", I), "", "R", pAction)
                        Call pAddAppsNotification(cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)), pDsDetail, pDsHeader, pAction, "MIPR")
                    Case "MISL"
                        Call cls05MI.MISL(pDsHeader, pDsDetail, I, "RECV")
                        Call pAddAppsNotification(cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)), pDsDetail, pDsHeader, pAction, "MISL")
                    Case "HPFR"
                        Call cls05BD.VHP01_HPBTRN01_UPDATE(GetDsValue(pDsHeader, "Cheque"), GetDsValue(pDsHeader, "chequedate") _
                          , "ZR-" & GetDsValue(pDsDetail, "code", I), GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsHeader, "PaymentType"),
                          GetDsValue(pDsDetail, "VoucherNumber", I), pAction, GetDsValue(pDsDetail, "Due_Dt", I),
                          Val(GetDsValue(pDsDetail, "insnumb", I)), Val(GetDsValue(pDsDetail, "InsPaid", I)), Val(GetDsValue(pDsDetail, "Lte_Pd", I)),
                          -Val(GetDsValue(pDsDetail, "InstAmt", I)), Val(GetDsValue(pDsDetail, "Balance", I)), Val(GetDsValue(pDsDetail, "AppliedBase", I)),
                          Val(GetDsValue(pDsDetail, "fla_ppd", I)), Val(GetDsValue(pDsDetail, "fla_ipd", I)), Val(GetDsValue(pDsDetail, "r78_ppd", I)),
                          Val(GetDsValue(pDsDetail, "r78_ipd", I)), GetDsValue(pDsDetail, "CostCode", I), 0,
                          Val(GetDsValue(pDsDetail, "Rebate", I)), Val(GetDsValue(pDsDetail, "InsFrom", I)), Val(GetDsValue(pDsDetail, "InsTo", I)), GetDsValue(pDsDetail, "subcode", I),
                          GetDsValue(pDsDetail, "code", I), "RECV", GetDsValue(pDsHeader, "receiptdate"), GetDsValue(pDsDetail, "staffid", I), GetDsValue(pDsDetail, "entrydate", I), GetDsValue(pDsDetail, "lastaddeditstaff", I), GetDsValue(pDsDetail, "lastaddedit", I))

                        Call cls05BD.vhp01_HPBLOK01_Close(GetDsValue(pDsDetail, "subcode", I), GetDsValue(pDsDetail, "RefType", I), "C",
                          GetDsValue(pDsHeader, "receiptdate"), Val(GetDsValue(pDsDetail, "InstAmt", I)), 0,
                          pAction, GetDsValue(pDsDetail, "VoucherNumber", I), "", GetDsValue(pDsHeader, "receiptdate"), pPrompt)
                    Case "HPOP" 'here not need  check is udpate or reverse, it is base on HPHI
                        Dim Ds_Recv = cls00Connection.getDataSet("select sum(b.AppliedBase) as SumRecv from m02Recv A Inner join m02RecvDet B on a.VoucherNumber=b.VoucherNumber
                                                                    where b.SubCode='HPOP' and a.PostStatus='P' AND b.RefType='" & GetDsValue(pDsDetail, "RefType", I) & "'")
                        Dim Ds_Payv = cls00Connection.getDataSet("select sum(b.AppliedBase) as SumPayv from m02Payv A Inner join m02PayvDet B on a.VoucherNumber=b.VoucherNumber
                                                                    where b.SubCode='HPOP' and a.PostStatus='P' AND b.RefType='" & GetDsValue(pDsDetail, "RefType", I) & "'")
                        Dim SumRecv As Decimal = IIf(RowCount(Ds_Recv) > 0, Format2Value(GetDsValue(Ds_Recv, "SumRecv")), 0)
                        Dim SumPayv As Decimal = IIf(RowCount(Ds_Payv) > 0, Format2Value(GetDsValue(Ds_Payv, "SumPayv")), 0)
                        Dim updateHPMasterOverpaidSql = "Update HPMAST01 set Overpaid = " & SumRecv - SumPayv & " where hp_ac='" & GetDsValue(pDsDetail, "RefType", I) & "'"
                        cls00Connection.UpdateDataZW(updateHPMasterOverpaidSql)
                    Case "HPHI"
                        Try
                            Call cls00Common.SetScreenType(cls00Common.pGetFiledValue("HPMast01", "ScreenType", "HP_AC", GetDsValue(pDsDetail, "RefType", I), vpConnStrZW))

                            Dim DsFee_TRAN As New DataSet
                            DsFee_TRAN = cls00Connection.getDataSet("select * from M02RECVDET_HPTRAN WHERE VoucherNumber='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "VoucherNumber")) & "' and RecvDetSQLCode='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "code", I)) & "' ")

                            Call VHP01_HPTRAN01_UPDATE("HPHI", GetDsValue(pDsHeader, "Cheque"), Format(CDate(GetDsValue(pDsHeader, "ReceiptDate")), "yyyy/MM/dd"), GetDsValue(pDsDetail, "code", I), GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsHeader, "PaymentType"), GetDsValue(pDsHeader, "VoucherNumber"), pAction, GetDsValue(pDsDetail, "Due_Dt", I), Val(GetDsValue(pDsDetail, "insnumb", I)), Val(GetDsValue(pDsDetail, "InsPaid", I)), Val(GetDsValue(pDsDetail, "Lte_Pct", I)), Val(GetDsValue(pDsDetail, "Lte_Due", I)), Val(GetDsValue(pDsDetail, "Lte_Pd", I)), Val(GetDsValue(pDsDetail, "InstAmt", I)), Val(GetDsValue(pDsDetail, "Balance", I)),
                             Val(GetDsValue(pDsDetail, "Post_Due", I)), Val(GetDsValue(pDsDetail, "Post_Pd", I)), Val(GetDsValue(pDsDetail, "AppliedBase", I)), Val(GetDsValue(pDsDetail, "fla_ppd", I)), Val(GetDsValue(pDsDetail, "fla_ipd", I)), Val(GetDsValue(pDsDetail, "r78_ppd", I)), Val(GetDsValue(pDsDetail, "r78_ipd", I)), Val(GetDsValue(pDsDetail, "inst_due", I)), Val(GetDsValue(pDsDetail, "InsFrom", I)), Val(GetDsValue(pDsDetail, "InsTo", I)), Val(GetDsValue(pDsDetail, "AddChgsPd", I)), Val(GetDsValue(pDsDetail, "processFee", I)), GetDsValue(pDsDetail, "STAFFID", I), GetDsValue(pDsDetail, "EntryDate", I), GetDsValue(pDsDetail, "LastAddEditStaff", I), GetDsValue(pDsDetail, "LastAddEdit", I), Val(GetDsValue(pDsDetail, "AddnLateSvcChg", I)), GetDsValue(pDsDetail, "Description", I), GetDsValue(pDsHeader, "ContactType"), GetDsValue(pDsHeader, "CustomerCode"), GetDsValue(pDsHeader, "ReceiptFrom"), GetDsValue(pDsDetail, "Sc4_dt", I), GetDsValue(pDsDetail, "SC4_EXPDT", I), GetDsValue(pDsDetail, "Repolet_dt", I), GetDsValue(pDsDetail, "Repo_dt", I), GetDsValue(pDsDetail, "Sc5_dt", I), GetDsValue(pDsDetail, "SC5_EXPDT", I),
                             Val(GetDsValue(DsFee_TRAN, "LateChargesDue")), Val(GetDsValue(DsFee_TRAN, "bal_lteDue")), Val(GetDsValue(DsFee_TRAN, "TotalLateChargesOverDue")), Val(GetDsValue(DsFee_TRAN, "ReminderFeeDue")), Val(GetDsValue(DsFee_TRAN, "Sch4FeeDue")), Val(GetDsValue(DsFee_TRAN, "Sch5FeeDue")), Val(GetDsValue(DsFee_TRAN, "FinalLetterFeeDue")), Val(GetDsValue(DsFee_TRAN, "WarningLet_feeDue")), Val(GetDsValue(DsFee_TRAN, "RepoSearchFeeDue")), Val(GetDsValue(DsFee_TRAN, "Fee2ChargesDue")), Val(GetDsValue(DsFee_TRAN, "TotalLateChargesDue")), Val(GetDsValue(DsFee_TRAN, "AddnSvcChargesDue")), Val(GetDsValue(DsFee_TRAN, "GIROFeeDue")), Val(GetDsValue(DsFee_TRAN, "ChqFeeDue")), Val(GetDsValue(DsFee_TRAN, "TotalAddnSvcChargesDue")), Val(GetDsValue(DsFee_TRAN, "TotalPayableDue")),
                             Val(GetDsValue(DsFee_TRAN, "LateChargesPD")), Val(GetDsValue(DsFee_TRAN, "bal_ltePD")), Val(GetDsValue(DsFee_TRAN, "TotalLateChargesOverPD")), Val(GetDsValue(DsFee_TRAN, "ReminderFeePD")), Val(GetDsValue(DsFee_TRAN, "Sch4FeePD")), Val(GetDsValue(DsFee_TRAN, "Sch5FeePD")), Val(GetDsValue(DsFee_TRAN, "FinalLetterFeePD")), Val(GetDsValue(DsFee_TRAN, "WarningLet_feePD")), Val(GetDsValue(DsFee_TRAN, "RepoSearchFeePD")), Val(GetDsValue(DsFee_TRAN, "Fee2ChargesPD")), Val(GetDsValue(DsFee_TRAN, "TotalLateChargesPD")), Val(GetDsValue(DsFee_TRAN, "AddnSvcChargesPD")), Val(GetDsValue(DsFee_TRAN, "GIROFeePD")), Val(GetDsValue(DsFee_TRAN, "ChqFeePD")), Val(GetDsValue(DsFee_TRAN, "TotalAddnSvcChargesPD")), Val(GetDsValue(DsFee_TRAN, "TotalPayablePD")), 1, Val(GetDsValue(pDsHeader, "CheqRtrnSourceID")), Format2Value(GetDsValue(pDsDetail, "AddBackInt", I)), Format2Value(GetDsValue(pDsDetail, "Rebate", I)))

                            Dim Ac_Status As String = ""
                            If GetDsValue(pDsDetail, "HP_CLOSEACC", I) <> "Y" OrElse pAction.ToUpper = "R" Then
                                Ac_Status = "O"
                            Else
                                Ac_Status = "C"
                            End If

                            Dim Lte_Status As String = ""
                            Dim dsCheckLteStatus As DataSet = cls00Connection.getDataSetZW("SELECT SUM(LTE_DUE) AS LTE_DUE, SUM(AddnLateSvcChg) AS AddnLateSvcChg, SUM(lte_pd) AS lte_pd " &
                                                                                       "FROM HPTRAN01 WHERE HP_AC ='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "'")
                            If RowCount(dsCheckLteStatus) > 0 Then
                                If Format2Value(GetDsValue(dsCheckLteStatus, "LTE_DUE")) + Format2Value(GetDsValue(dsCheckLteStatus, "AddnLateSvcChg")) - Format2Value(GetDsValue(dsCheckLteStatus, "lte_pd")) = 0 Then
                                    Lte_Status = "C"
                                End If
                            End If
                            dsCheckLteStatus.Clear()
                            dsCheckLteStatus.Dispose()

                            Call vhp01_HPMAST01_Close("HPHI", GetDsValue(pDsDetail, "RefType", I), Ac_Status, Val(GetDsValue(pDsDetail, "ProfLoss", I)), Val(GetDsValue(pDsDetail, "Lte_pd", I)), Val(GetDsValue(pDsDetail, "othr_chg", I)), "N", GetDsValue(pDsHeader, "ReceiptDate"), Lte_Status, Val(GetDsValue(pDsDetail, "Rebate", I)), GetDsValue(pDsDetail, "Set_By", I), Val(GetDsValue(pDsDetail, "InstAmt", I)), Val(GetDsValue(pDsDetail, "AppliedBase", I)), Val(GetDsValue(pDsDetail, "Rebate_Mth", I)), Val(GetDsValue(pDsDetail, "ProcessFee", I)), Val(GetDsValue(pDsDetail, "ProcessFeePct", I)), Val(GetDsValue(pDsDetail, "Commission", I)), Val(GetDsValue(pDsDetail, "adminfee", I)), Val(GetDsValue(pDsDetail, "repo_fee", I)), Val(GetDsValue(pDsDetail, "storefee", I)), Val(GetDsValue(pDsDetail, "insurfee", I)), Val(GetDsValue(pDsDetail, "AddChgsPd", I)), pAction, GetDsValue(pDsDetail, "HP_CLOSEACC", I), IIf(GetDsValue(pDsHeader, "cheque").EndsWith("-R"), True, False))

                            If GetDsValue(pDsDetail, "Source", I) = "HPPD" Then
                                Call cls05HP.m05HPPostDatedCheque_RecvUpdate(Val(GetDsValue(pDsDetail, "RefSQLID", I)), GetDsValue(pDsHeader, "VoucherNumber"), pAction)
                            End If

                            If pAction = "U" Then
                                If vppZwheelsAutopRecv = "N" Then
                                    Dim HPHI_Status As New DataSet
                                    HPHI_Status = cls00Connection.getDataSetZW("select Ac_Status from HPMAST01 WHERE HP_AC ='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "'")
                                    If GetDsValue(HPHI_Status, "Ac_Status") <> "C" Then
                                        vhp01_HPMAST01_Clear_Sc4_dt(GetDsValue(pDsDetail, "RefType", I), pDsDetail, I)
                                    End If
                                    HPHI_Status.Clear() : HPHI_Status.Dispose()
                                Else
                                    vhp01_HPMAST01_Clear_Sc4_dt(GetDsValue(pDsDetail, "RefType", I), pDsDetail, I)
                                End If
                                'insert ZWAddCharges from M02RECVDET_HPTRAN
                                Call pAddChargesRecord(DsFee_TRAN, pDsDetail, I)
                                Call Recal_AddChgs(GetDsValue(pDsDetail, "RefType", I))
                                Call pAddAppsNotification(cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)), pDsDetail, pDsHeader, "U", "HPHI")

                                DsFee_TRAN.Clear() : DsFee_TRAN.Dispose()
                                cls00Connection.UpdateDataZW("UPDATE ZWAddCharges SET STATUS='P' where Module='HPHI' and KeyRefNo='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "' and Reg_no='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "CostCode", I)) & "'  and TransRef='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "VoucherNumber")) & "' and TransType='RECV' and status='O'")
                            Else
                                cls00Connection.UpdateDataZW("UPDATE ZWAddCharges SET STATUS='O' where Module='HPHI' and KeyRefNo='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "' and Reg_no='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "CostCode", I)) & "'  and TransRef='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "VoucherNumber")) & "' and TransType='RECV' and status='P'")
                            End If
                            If pAction = "R" Then
                                Dim remark As String = "REVERSE RECEIPT DATE :" & CDate(GetDsValue(pDsHeader, "ReceiptDate")).Date & " ON " & Now.Date & vpReason
                                Call cls05HP.PINSERTHPACEVENT("R-HPHI", Now(), vpStaffId, Val(GetDsValue(pDsDetail, "VALUEBASE", I)), remark, "HP", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "CostCode", I), Now.Date)
                                vhp01_HPMAST01_Clear_Sc4_dt_Reverse(GetDsValue(pDsDetail, "RefType", I), pDsDetail, I)
                                Call cls05HP.pDeleteFromAddCharges(pDsHeader, pDsDetail, I)
                                Call pAddAppsNotification(cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)), pDsDetail, pDsHeader, "R", "HPHI")
                            End If
                            cls05HP.RecalculateBalanceOfTransaction(GetDsValue(pDsDetail, "RefType", I), True, pPrompt)
                            cls05HP.RecalculateInstDue(GetDsValue(pDsDetail, "RefType", I), True)
                            cls05HP.RecalMasterAccordingToTranx(GetDsValue(pDsDetail, "RefType", I), True, pPrompt)
                            Call Recal_AddChgs(GetDsValue(pDsDetail, "RefType", I))

                        Catch ex As Exception
                            Throw ex
                        Finally
                            Call cls00Common.ResetScreenType()
                        End Try

                    Case "HPHS"
                        Try
                            Call cls00Common.SetScreenType(cls00Common.pGetFiledValue("HPMast01", "ScreenType", "HP_AC", GetDsValue(pDsDetail, "RefType", I), vpConnStrZW))

                            Dim DsFee_TRAN As New DataSet
                            DsFee_TRAN = cls00Connection.getDataSet("select * from M02RECVDET_HPTRAN  WHERE VoucherNumber='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "VoucherNumber")) & "' and RecvDetSQLCode='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "code", I)) & "' ")

                            Call VHP01_HPTRAN01_UPDATE("HPHS", GetDsValue(pDsHeader, "Cheque"), GetDsValue(pDsHeader, "ReceiptDate"), GetDsValue(pDsDetail, "code", I), GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsHeader, "PaymentType"), GetDsValue(pDsHeader, "VoucherNumber"), pAction, GetDsValue(pDsDetail, "Due_Dt", I), Val(GetDsValue(pDsDetail, "insnumb", I)), Val(GetDsValue(pDsDetail, "InsPaid", I)), Val(GetDsValue(pDsDetail, "Lte_Pct", I)), Val(GetDsValue(pDsDetail, "Lte_Due", I)), Val(GetDsValue(pDsDetail, "Lte_Pd", I)), Val(GetDsValue(pDsDetail, "InstAmt", I)), Val(GetDsValue(pDsDetail, "Balance", I)),
                              Val(GetDsValue(pDsDetail, "Post_Due", I)), Val(GetDsValue(pDsDetail, "Post_Pd", I)), Val(GetDsValue(pDsDetail, "AppliedBase", I)), Val(GetDsValue(pDsDetail, "fla_ppd", I)), Val(GetDsValue(pDsDetail, "fla_ipd", I)), Val(GetDsValue(pDsDetail, "r78_ppd", I)), Val(GetDsValue(pDsDetail, "r78_ipd", I)), Val(GetDsValue(pDsDetail, "inst_due", I)), Val(GetDsValue(pDsDetail, "InsFrom", I)), Val(GetDsValue(pDsDetail, "InsTo", I)), Val(GetDsValue(pDsDetail, "AddChgsPd", I)), Val(GetDsValue(pDsDetail, "processFee", I)), GetDsValue(pDsDetail, "STAFFID", I), GetDsValue(pDsDetail, "EntryDate", I), GetDsValue(pDsDetail, "LastAddEditStaff", I), GetDsValue(pDsDetail, "LastAddEdit", I), Val(GetDsValue(pDsDetail, "AddnLateSvcChg", I)), GetDsValue(pDsDetail, "Description", I), GetDsValue(pDsHeader, "ContactType"), GetDsValue(pDsHeader, "CustomerCode"), GetDsValue(pDsHeader, "ReceiptFrom"), GetDsValue(pDsDetail, "Sc4_dt", I), GetDsValue(pDsDetail, "SC4_EXPDT", I), GetDsValue(pDsDetail, "Repolet_dt", I), GetDsValue(pDsDetail, "Repo_dt", I), GetDsValue(pDsDetail, "Sc5_dt", I), GetDsValue(pDsDetail, "SC5_EXPDT", I),
                                 Val(GetDsValue(DsFee_TRAN, "LateChargesDue")), Val(GetDsValue(DsFee_TRAN, "bal_lteDue")), Val(GetDsValue(DsFee_TRAN, "TotalLateChargesOverDue")), Val(GetDsValue(DsFee_TRAN, "ReminderFeeDue")), Val(GetDsValue(DsFee_TRAN, "Sch4FeeDue")), Val(GetDsValue(DsFee_TRAN, "Sch5FeeDue")), Val(GetDsValue(DsFee_TRAN, "FinalLetterFeeDue")), Val(GetDsValue(DsFee_TRAN, "WarningLet_feeDue")), Val(GetDsValue(DsFee_TRAN, "RepoSearchFeeDue")), Val(GetDsValue(DsFee_TRAN, "Fee2ChargesDue")), Val(GetDsValue(DsFee_TRAN, "TotalLateChargesDue")), Val(GetDsValue(DsFee_TRAN, "AddnSvcChargesDue")), Val(GetDsValue(DsFee_TRAN, "GIROFeeDue")), Val(GetDsValue(DsFee_TRAN, "ChqFeeDue")), Val(GetDsValue(DsFee_TRAN, "TotalAddnSvcChargesDue")), Val(GetDsValue(DsFee_TRAN, "TotalPayableDue")),
                                 Val(GetDsValue(DsFee_TRAN, "LateChargesPD")), Val(GetDsValue(DsFee_TRAN, "bal_ltePD")), Val(GetDsValue(DsFee_TRAN, "TotalLateChargesOverPD")), Val(GetDsValue(DsFee_TRAN, "ReminderFeePD")), Val(GetDsValue(DsFee_TRAN, "Sch4FeePD")), Val(GetDsValue(DsFee_TRAN, "Sch5FeePD")), Val(GetDsValue(DsFee_TRAN, "FinalLetterFeePD")), Val(GetDsValue(DsFee_TRAN, "WarningLet_feePD")), Val(GetDsValue(DsFee_TRAN, "RepoSearchFeePD")), Val(GetDsValue(DsFee_TRAN, "Fee2ChargesPD")), Val(GetDsValue(DsFee_TRAN, "TotalLateChargesPD")), Val(GetDsValue(DsFee_TRAN, "AddnSvcChargesPD")), Val(GetDsValue(DsFee_TRAN, "GIROFeePD")), Val(GetDsValue(DsFee_TRAN, "ChqFeePD")), Val(GetDsValue(DsFee_TRAN, "TotalAddnSvcChargesPD")), Val(GetDsValue(DsFee_TRAN, "TotalPayablePD")), vbNull, Val(GetDsValue(pDsHeader, "CheqRtrnSourceID")), Format2Value(GetDsValue(pDsDetail, "AddBackInt", I)), Format2Value(GetDsValue(pDsDetail, "Rebate", I)))

                            Dim Ac_Status As String = "O"
                            If pAction.ToUpper = "R" OrElse GetDsValue(pDsHeader, "cheque").EndsWith("-R") Then
                                Ac_Status = "O"
                            Else
                                Ac_Status = "C"
                            End If

                            If Val(GetDsValue(pDsHeader, "CheqRtrnSourceID")) <> 0 Then
                                Call vhp01_HPMAST01_Close("HPHS", GetDsValue(pDsDetail, "RefType", I), Ac_Status, Val(GetDsValue(pDsDetail, "ProfLoss", I)), Val(GetDsValue(pDsDetail, "Lte_pd", I)), Val(GetDsValue(pDsDetail, "othr_chg", I)), GetDsValue(pDsDetail, "SET_TYPE", I), GetDsValue(pDsHeader, "ReceiptDate"), IIf(Val(GetDsValue(pDsDetail, "bal_lte", I)) - Val(GetDsValue(pDsDetail, "Lte_pd", I)) = 0, "C", ""), 0, GetDsValue(pDsDetail, "Set_By", I), Val(GetDsValue(pDsDetail, "set_Due", I)), Val(GetDsValue(pDsDetail, "Set_amt", I)), Val(GetDsValue(pDsDetail, "Rebate_Mth", I)), Val(GetDsValue(pDsDetail, "ProcessFee", I)), Val(GetDsValue(pDsDetail, "ProcessFeePct", I)), Val(GetDsValue(pDsDetail, "Commission", I)), Val(GetDsValue(pDsDetail, "adminfee", I)), Val(GetDsValue(pDsDetail, "repo_fee", I)), Val(GetDsValue(pDsDetail, "storefee", I)), Val(GetDsValue(pDsDetail, "insurfee", I)), Val(GetDsValue(pDsDetail, "ADDCHGSPD", I)), pAction, "", IIf(GetDsValue(pDsHeader, "cheque").EndsWith("-R"), True, False))
                            Else
                                Call vhp01_HPMAST01_Close("HPHS", GetDsValue(pDsDetail, "RefType", I), Ac_Status, Val(GetDsValue(pDsDetail, "ProfLoss", I)), Val(GetDsValue(pDsDetail, "Lte_pd", I)), Val(GetDsValue(pDsDetail, "othr_chg", I)), GetDsValue(pDsDetail, "SET_TYPE", I), GetDsValue(pDsHeader, "ReceiptDate"), IIf(Val(GetDsValue(pDsDetail, "bal_lte", I)) - Val(GetDsValue(pDsDetail, "Lte_pd", I)) = 0, "C", ""), Val(GetDsValue(pDsDetail, "Rebate", I)) - Val(GetDsValue(pDsDetail, "AddBackInt", I)), GetDsValue(pDsDetail, "Set_By", I), Val(GetDsValue(pDsDetail, "set_Due", I)), Val(GetDsValue(pDsDetail, "Set_amt", I)), Val(GetDsValue(pDsDetail, "Rebate_Mth", I)), Val(GetDsValue(pDsDetail, "ProcessFee", I)), Val(GetDsValue(pDsDetail, "ProcessFeePct", I)), Val(GetDsValue(pDsDetail, "Commission", I)), Val(GetDsValue(pDsDetail, "adminfee", I)), Val(GetDsValue(pDsDetail, "repo_fee", I)), Val(GetDsValue(pDsDetail, "storefee", I)), Val(GetDsValue(pDsDetail, "insurfee", I)), Val(GetDsValue(pDsDetail, "ADDCHGSPD", I)), pAction, "", IIf(GetDsValue(pDsHeader, "cheque").EndsWith("-R"), True, False))
                            End If

                            Call pUpdateHPHS(pAction, GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsHeader, "ReceiptDate"), GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "Code"))

                            If pAction = "U" Then
                                If vppZwheelsAutopRecv = "Y" Then
                                    vhp01_HPMAST01_Clear_Sc4_dt(GetDsValue(pDsDetail, "RefType", I), pDsDetail, I)
                                End If
                                'insert ZWAddCharges from M02RECVDET_HPTRAN
                                Call pAddChargesRecord(DsFee_TRAN, pDsDetail, I)
                                Call Recal_AddChgs(GetDsValue(pDsDetail, "RefType", I))
                                Call pAddAppsNotification(cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)), pDsDetail, pDsHeader, "U", "HPHS")

                                DsFee_TRAN.Clear() : DsFee_TRAN.Dispose()

                                cls00Connection.UpdateDataZW("UPDATE ZWAddCharges SET STATUS='P' where Module='HPHI' and KeyRefNo='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "' and Reg_no='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "CostCode", I)) & "'  and TransRef='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "VoucherNumber")) & "' and TransType='RECV' and status='O'")
                            Else
                                cls00Connection.UpdateDataZW("UPDATE ZWAddCharges SET STATUS='O' where Module='HPHI' and KeyRefNo='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "' and Reg_no='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "CostCode", I)) & "'  and TransRef='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "VoucherNumber")) & "' and TransType='RECV' and status='P'")
                            End If

                            If pAction = "R" Then
                                Dim remark As String = "REVERSE RECEIPT DATE :" & CDate(GetDsValue(pDsHeader, "ReceiptDate")).Date & " ON " & Now.Date & vpReason
                                Call cls05HP.PINSERTHPACEVENT("R-HPHS", Now(), vpStaffId, Val(GetDsValue(pDsDetail, "VALUEBASE", I)), remark, "HP", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "CostCode", I), Now.Date)
                                Call vhp01_HPMAST01_Clear_Sc4_dt_Reverse(GetDsValue(pDsDetail, "RefType", I), pDsDetail, I)
                                Call cls05HP.pDeleteFromAddCharges(pDsHeader, pDsDetail, I)
                                Call pAddAppsNotification(cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)), pDsDetail, pDsHeader, "R", "HPHS")
                            End If
                            cls05HP.RecalculateBalanceOfTransaction(GetDsValue(pDsDetail, "RefType", I), True)
                            cls05HP.RecalculateInstDue(GetDsValue(pDsDetail, "RefType", I), True)
                            cls05HP.RecalMasterAccordingToTranx(GetDsValue(pDsDetail, "RefType", I), True)
                            Call Recal_AddChgs(GetDsValue(pDsDetail, "RefType", I))
                        Catch ex As Exception
                            Throw ex
                        Finally
                            cls00Common.ResetScreenType()
                        End Try

                    Case "MLIN"
                        Dim DsFee_TRAN As New DataSet
                        DsFee_TRAN = cls00Connection.getDataSet("select * from M02RECVDET_HPTRAN  WHERE VoucherNumber='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "VoucherNumber")) & "' and RecvDetSQLCode='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "code", I)) & "' ")

                        Call VHP01_HPTRAN01_UPDATE("MLIN", GetDsValue(pDsHeader, "Cheque"), Format(CDate(GetDsValue(pDsHeader, "ReceiptDate")), "yyyy/MM/dd"), GetDsValue(pDsDetail, "code", I), GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsHeader, "PaymentType"), GetDsValue(pDsHeader, "VoucherNumber"), pAction, GetDsValue(pDsDetail, "Due_Dt", I), Val(GetDsValue(pDsDetail, "insnumb", I)), Val(GetDsValue(pDsDetail, "InsPaid", I)), Val(GetDsValue(pDsDetail, "Lte_Pct", I)), Val(GetDsValue(pDsDetail, "Lte_Due", I)), Val(GetDsValue(pDsDetail, "Lte_Pd", I)), Val(GetDsValue(pDsDetail, "InstAmt", I)), Val(GetDsValue(pDsDetail, "Balance", I)),
                             Val(GetDsValue(pDsDetail, "Post_Due", I)), Val(GetDsValue(pDsDetail, "Post_Pd", I)), Val(GetDsValue(pDsDetail, "AppliedBase", I)), Val(GetDsValue(pDsDetail, "fla_ppd", I)), Val(GetDsValue(pDsDetail, "fla_ipd", I)), Val(GetDsValue(pDsDetail, "r78_ppd", I)), Val(GetDsValue(pDsDetail, "r78_ipd", I)), Val(GetDsValue(pDsDetail, "inst_due", I)), Val(GetDsValue(pDsDetail, "InsFrom", I)), Val(GetDsValue(pDsDetail, "InsTo", I)), Val(GetDsValue(pDsDetail, "AddChgsPd", I)), Val(GetDsValue(pDsDetail, "processFee", I)), GetDsValue(pDsDetail, "STAFFID", I), GetDsValue(pDsDetail, "EntryDate", I), GetDsValue(pDsDetail, "LastAddEditStaff", I), GetDsValue(pDsDetail, "LastAddEdit", I), Val(GetDsValue(pDsDetail, "AddnLateSvcChg", I)), GetDsValue(pDsDetail, "Description", I), GetDsValue(pDsHeader, "ContactType"), GetDsValue(pDsHeader, "CustomerCode"), GetDsValue(pDsHeader, "ReceiptFrom"), GetDsValue(pDsDetail, "Sc4_dt", I), GetDsValue(pDsDetail, "SC4_EXPDT", I), GetDsValue(pDsDetail, "Repolet_dt", I), GetDsValue(pDsDetail, "Repo_dt", I), GetDsValue(pDsDetail, "Sc5_dt", I), GetDsValue(pDsDetail, "SC5_EXPDT", I),
                             Val(GetDsValue(DsFee_TRAN, "LateChargesDue")), Val(GetDsValue(DsFee_TRAN, "bal_lteDue")), Val(GetDsValue(DsFee_TRAN, "TotalLateChargesOverDue")), Val(GetDsValue(DsFee_TRAN, "ReminderFeeDue")), Val(GetDsValue(DsFee_TRAN, "Sch4FeeDue")), Val(GetDsValue(DsFee_TRAN, "Sch5FeeDue")), Val(GetDsValue(DsFee_TRAN, "FinalLetterFeeDue")), Val(GetDsValue(DsFee_TRAN, "WarningLet_feeDue")), Val(GetDsValue(DsFee_TRAN, "RepoSearchFeeDue")), Val(GetDsValue(DsFee_TRAN, "Fee2ChargesDue")), Val(GetDsValue(DsFee_TRAN, "TotalLateChargesDue")), Val(GetDsValue(DsFee_TRAN, "AddnSvcChargesDue")), Val(GetDsValue(DsFee_TRAN, "GIROFeeDue")), Val(GetDsValue(DsFee_TRAN, "ChqFeeDue")), Val(GetDsValue(DsFee_TRAN, "TotalAddnSvcChargesDue")), Val(GetDsValue(DsFee_TRAN, "TotalPayableDue")),
                             Val(GetDsValue(DsFee_TRAN, "LateChargesPD")), Val(GetDsValue(DsFee_TRAN, "bal_ltePD")), Val(GetDsValue(DsFee_TRAN, "TotalLateChargesOverPD")), Val(GetDsValue(DsFee_TRAN, "ReminderFeePD")), Val(GetDsValue(DsFee_TRAN, "Sch4FeePD")), Val(GetDsValue(DsFee_TRAN, "Sch5FeePD")), Val(GetDsValue(DsFee_TRAN, "FinalLetterFeePD")), Val(GetDsValue(DsFee_TRAN, "WarningLet_feePD")), Val(GetDsValue(DsFee_TRAN, "RepoSearchFeePD")), Val(GetDsValue(DsFee_TRAN, "Fee2ChargesPD")), Val(GetDsValue(DsFee_TRAN, "TotalLateChargesPD")), Val(GetDsValue(DsFee_TRAN, "AddnSvcChargesPD")), Val(GetDsValue(DsFee_TRAN, "GIROFeePD")), Val(GetDsValue(DsFee_TRAN, "ChqFeePD")), Val(GetDsValue(DsFee_TRAN, "TotalAddnSvcChargesPD")), Val(GetDsValue(DsFee_TRAN, "TotalPayablePD")))

                        DsFee_TRAN.Clear() : DsFee_TRAN.Dispose()

                        Dim Ac_Status As String = ""
                        If GetDsValue(pDsDetail, "HP_CLOSEACC", I) = "N" Then
                            Ac_Status = "O"
                        Else
                            Ac_Status = "C"
                        End If
                        Call vhp01_HPMAST01_Close("MLIN", GetDsValue(pDsDetail, "RefType", I), Ac_Status, Val(GetDsValue(pDsDetail, "ProfLoss", I)), Val(GetDsValue(pDsDetail, "Lte_pd", I)), Val(GetDsValue(pDsDetail, "othr_chg", I)), "N", GetDsValue(pDsHeader, "ReceiptDate"), IIf(Val(GetDsValue(pDsDetail, "bal_lte", I)) - Val(GetDsValue(pDsDetail, "Lte_pd", I)) = 0, "C", ""), Val(GetDsValue(pDsDetail, "Rebate", I)), GetDsValue(pDsDetail, "Set_By", I), Val(GetDsValue(pDsDetail, "InstAmt", I)), Val(GetDsValue(pDsDetail, "AppliedBase", I)), Val(GetDsValue(pDsDetail, "Rebate_Mth", I)), Val(GetDsValue(pDsDetail, "ProcessFee", I)), Val(GetDsValue(pDsDetail, "ProcessFeePct", I)), Val(GetDsValue(pDsDetail, "Commission", I)), Val(GetDsValue(pDsDetail, "adminfee", I)), Val(GetDsValue(pDsDetail, "repo_fee", I)), Val(GetDsValue(pDsDetail, "storefee", I)), Val(GetDsValue(pDsDetail, "insurfee", I)), Val(GetDsValue(pDsDetail, "AddChgsPd", I)), pAction, GetDsValue(pDsDetail, "HP_CLOSEACC", I))

                        If pAction = "U" Then
                            If vppZwheelsAutopRecv = "N" Then
                                Dim HPHI_Status As New DataSet
                                HPHI_Status = cls00Connection.getDataSetZW("select Ac_Status from HPMAST01 WHERE HP_AC ='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "'")
                                If GetDsValue(HPHI_Status, "Ac_Status") <> "C" Then
                                    vhp01_HPMAST01_Clear_Sc4_dt(GetDsValue(pDsDetail, "RefType", I), pDsDetail, I)
                                End If
                                HPHI_Status.Clear() : HPHI_Status.Dispose()
                            Else
                                vhp01_HPMAST01_Clear_Sc4_dt(GetDsValue(pDsDetail, "RefType", I), pDsDetail, I)
                            End If
                            cls00Connection.UpdateDataZW("UPDATE ZWAddCharges SET STATUS='P' where Module='MLIN' and KeyRefNo='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "' and Reg_no='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "CostCode", I)) & "'  and TransRef='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "VoucherNumber")) & "' and TransType='RECV' and status='O'")
                        Else
                            cls00Connection.UpdateDataZW("UPDATE ZWAddCharges SET STATUS='O' where Module='MLIN' and KeyRefNo='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "' and Reg_no='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "CostCode", I)) & "'  and TransRef='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "VoucherNumber")) & "' and TransType='RECV' and status='P'")
                        End If
                        If pAction = "R" Then
                            Dim remark As String = "REVERSE RECEIPT DATE :" & CDate(GetDsValue(pDsHeader, "ReceiptDate")).Date & " ON " & Now.Date & vpReason
                            Call cls05HP.PINSERTHPACEVENT("R-MLIN", Now(), vpStaffId, Val(GetDsValue(pDsDetail, "VALUEBASE", I)), remark, "ML", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "CostCode", I), Now.Date)
                        End If
                        cls05HP.RecalculateBalanceOfTransaction(GetDsValue(pDsDetail, "RefType", I), True)
                        cls05HP.RecalculateInstDue(GetDsValue(pDsDetail, "RefType", I), True)
                        cls05HP.RecalMasterAccordingToTranx(GetDsValue(pDsDetail, "RefType", I), True)

                    Case "MLSE"

                        Dim DsFee_TRAN As New DataSet
                        DsFee_TRAN = cls00Connection.getDataSet("select * from M02RECVDET_HPTRAN  WHERE VoucherNumber='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "VoucherNumber")) & "' and RecvDetSQLCode='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "code", I)) & "' ")

                        Call VHP01_HPTRAN01_UPDATE("MLSE", GetDsValue(pDsHeader, "Cheque"), GetDsValue(pDsHeader, "ReceiptDate"), GetDsValue(pDsDetail, "code", I), GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsHeader, "PaymentType"), GetDsValue(pDsHeader, "VoucherNumber"), pAction, GetDsValue(pDsDetail, "Due_Dt", I), Val(GetDsValue(pDsDetail, "insnumb", I)), Val(GetDsValue(pDsDetail, "InsPaid", I)), Val(GetDsValue(pDsDetail, "Lte_Pct", I)), Val(GetDsValue(pDsDetail, "Lte_Due", I)), Val(GetDsValue(pDsDetail, "Lte_Pd", I)), Val(GetDsValue(pDsDetail, "InstAmt", I)), Val(GetDsValue(pDsDetail, "Balance", I)),
                          Val(GetDsValue(pDsDetail, "Post_Due", I)), Val(GetDsValue(pDsDetail, "Post_Pd", I)), Val(GetDsValue(pDsDetail, "AppliedBase", I)), Val(GetDsValue(pDsDetail, "fla_ppd", I)), Val(GetDsValue(pDsDetail, "fla_ipd", I)), Val(GetDsValue(pDsDetail, "r78_ppd", I)), Val(GetDsValue(pDsDetail, "r78_ipd", I)), Val(GetDsValue(pDsDetail, "inst_due", I)), Val(GetDsValue(pDsDetail, "InsFrom", I)), Val(GetDsValue(pDsDetail, "InsTo", I)), Val(GetDsValue(pDsDetail, "AddChgsPd", I)), Val(GetDsValue(pDsDetail, "processFee", I)), GetDsValue(pDsDetail, "STAFFID", I), GetDsValue(pDsDetail, "EntryDate", I), GetDsValue(pDsDetail, "LastAddEditStaff", I), GetDsValue(pDsDetail, "LastAddEdit", I), Val(GetDsValue(pDsDetail, "AddnLateSvcChg", I)), GetDsValue(pDsDetail, "Description", I), GetDsValue(pDsHeader, "ContactType"), GetDsValue(pDsHeader, "CustomerCode"), GetDsValue(pDsHeader, "ReceiptFrom"), GetDsValue(pDsDetail, "Sc4_dt", I), GetDsValue(pDsDetail, "SC4_EXPDT", I), GetDsValue(pDsDetail, "Repolet_dt", I), GetDsValue(pDsDetail, "Repo_dt", I), GetDsValue(pDsDetail, "Sc5_dt", I), GetDsValue(pDsDetail, "SC5_EXPDT", I),
                             Val(GetDsValue(DsFee_TRAN, "LateChargesDue")), Val(GetDsValue(DsFee_TRAN, "bal_lteDue")), Val(GetDsValue(DsFee_TRAN, "TotalLateChargesOverDue")), Val(GetDsValue(DsFee_TRAN, "ReminderFeeDue")), Val(GetDsValue(DsFee_TRAN, "Sch4FeeDue")), Val(GetDsValue(DsFee_TRAN, "Sch5FeeDue")), Val(GetDsValue(DsFee_TRAN, "FinalLetterFeeDue")), Val(GetDsValue(DsFee_TRAN, "WarningLet_feeDue")), Val(GetDsValue(DsFee_TRAN, "RepoSearchFeeDue")), Val(GetDsValue(DsFee_TRAN, "Fee2ChargesDue")), Val(GetDsValue(DsFee_TRAN, "TotalLateChargesDue")), Val(GetDsValue(DsFee_TRAN, "AddnSvcChargesDue")), Val(GetDsValue(DsFee_TRAN, "GIROFeeDue")), Val(GetDsValue(DsFee_TRAN, "ChqFeeDue")), Val(GetDsValue(DsFee_TRAN, "TotalAddnSvcChargesDue")), Val(GetDsValue(DsFee_TRAN, "TotalPayableDue")),
                             Val(GetDsValue(DsFee_TRAN, "LateChargesPD")), Val(GetDsValue(DsFee_TRAN, "bal_ltePD")), Val(GetDsValue(DsFee_TRAN, "TotalLateChargesOverPD")), Val(GetDsValue(DsFee_TRAN, "ReminderFeePD")), Val(GetDsValue(DsFee_TRAN, "Sch4FeePD")), Val(GetDsValue(DsFee_TRAN, "Sch5FeePD")), Val(GetDsValue(DsFee_TRAN, "FinalLetterFeePD")), Val(GetDsValue(DsFee_TRAN, "WarningLet_feePD")), Val(GetDsValue(DsFee_TRAN, "RepoSearchFeePD")), Val(GetDsValue(DsFee_TRAN, "Fee2ChargesPD")), Val(GetDsValue(DsFee_TRAN, "TotalLateChargesPD")), Val(GetDsValue(DsFee_TRAN, "AddnSvcChargesPD")), Val(GetDsValue(DsFee_TRAN, "GIROFeePD")), Val(GetDsValue(DsFee_TRAN, "ChqFeePD")), Val(GetDsValue(DsFee_TRAN, "TotalAddnSvcChargesPD")), Val(GetDsValue(DsFee_TRAN, "TotalPayablePD")))

                        DsFee_TRAN.Clear() : DsFee_TRAN.Dispose()

                        'Terry Change No6 Parameter E to GetDsValue(pDsDetail, "SET_TYPE", I)
                        Call vhp01_HPMAST01_Close("MLSE", GetDsValue(pDsDetail, "RefType", I), "C", Val(GetDsValue(pDsDetail, "ProfLoss", I)), Val(GetDsValue(pDsDetail, "Lte_pd", I)), Val(GetDsValue(pDsDetail, "othr_chg", I)), GetDsValue(pDsDetail, "SET_TYPE", I), GetDsValue(pDsHeader, "ReceiptDate"), IIf(Val(GetDsValue(pDsDetail, "bal_lte", I)) - Val(GetDsValue(pDsDetail, "Lte_pd", I)) = 0, "C", ""), Val(GetDsValue(pDsDetail, "Rebate", I)), GetDsValue(pDsDetail, "Set_By", I), Val(GetDsValue(pDsDetail, "set_Due", I)), Val(GetDsValue(pDsDetail, "Set_amt", I)), Val(GetDsValue(pDsDetail, "Rebate_Mth", I)), Val(GetDsValue(pDsDetail, "ProcessFee", I)), Val(GetDsValue(pDsDetail, "ProcessFeePct", I)), Val(GetDsValue(pDsDetail, "Commission", I)), Val(GetDsValue(pDsDetail, "adminfee", I)), Val(GetDsValue(pDsDetail, "repo_fee", I)), Val(GetDsValue(pDsDetail, "storefee", I)), Val(GetDsValue(pDsDetail, "insurfee", I)), Val(GetDsValue(pDsDetail, "AddChgsPd", I)), pAction, "")

                        If pAction = "U" Then
                            If vppZwheelsAutopRecv = "Y" Then
                                vhp01_HPMAST01_Clear_Sc4_dt(GetDsValue(pDsDetail, "RefType", I), pDsDetail, I)
                            End If
                            cls00Connection.UpdateDataZW("UPDATE ZWAddCharges SET STATUS='P' where Module='MLIN' and KeyRefNo='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "' and Reg_no='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "CostCode", I)) & "'  and TransRef='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "VoucherNumber")) & "' and TransType='RECV' and status='O'")
                        Else
                            cls00Connection.UpdateDataZW("UPDATE ZWAddCharges SET STATUS='O' where Module='MLIN' and KeyRefNo='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "' and Reg_no='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "CostCode", I)) & "'  and TransRef='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "VoucherNumber")) & "' and TransType='RECV' and status='P'")
                        End If

                        If pAction = "R" Then
                            Dim remark As String = "REVERSE RECEIPT DATE :" & CDate(GetDsValue(pDsHeader, "ReceiptDate")).Date & " ON " & Now.Date & vpReason
                            Call cls05HP.PINSERTHPACEVENT("R-MLSE", Now(), vpStaffId, Val(GetDsValue(pDsDetail, "VALUEBASE", I)), remark, "ML", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "CostCode", I), Now.Date)
                        End If
                        cls05HP.RecalculateBalanceOfTransaction(GetDsValue(pDsDetail, "RefType", I), True)
                        cls05HP.RecalculateInstDue(GetDsValue(pDsDetail, "RefType", I), True)
                        cls05HP.RecalMasterAccordingToTranx(GetDsValue(pDsDetail, "RefType", I), True)

                    Case "HPCS"
                        Call cls05HP.VHP01_ZWAddCharges_Update("HPHI", GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "CostCode", I),
                            GetDsValue(pDsHeader, "ReceiptDate"), GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsDetail, "ItemCode", I) & "",
                            IIf(GSHPCSIncludeGST, Val(GetDsValue(pDsDetail, "AppliedBase", I)), Val(GetDsValue(pDsDetail, "ValueBase", I))), GetDsValue(pDsDetail, "Description", I), "ZA", "RECV", GetDsValue(pDsDetail, "code", I),
                            pAction, "CONVERT(SMALLDATETIME, '" & Now.Date & "', 103)", vpStaffId, GetDsValue(pDsDetail, "REVNO", I), "RECV")

                    Case "RICS"
                        Call cls21Hire.m21CostType_UpdateReverse("RECV", GetDsValue(pDsHeader, "VoucherNumber"), Val(GetDsValue(pDsDetail, "Code", I)),
                                         GetDsValue(pDsDetail, "LedgerCode", I), GetDsValue(pDsHeader, "ContactType"), GetDsValue(pDsHeader, "CustomerCode"),
                                         GetDsValue(pDsHeader, "ReceiptFrom"), GetDsValue(pDsHeader, "Cheque"), GetDsValue(pDsHeader, "ReceiptDate"),
                                         GetDsValue(pDsHeader, "CalendarPeriod"), GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsDetail, "RefType", I),
                                         GetDsValue(pDsDetail, "CostCode", I), Val(GetDsValue(pDsDetail, "ValueBase", I)), GetDsValue(pDsDetail, "Description", I),
                                         GetDsValue(pDsDetail, "Comments", I), GetDsValue(pDsDetail, "Comments", I), pAction)

                    Case "RIDP"
                        Call cls21Hire.RIDP_Deposit(pDsHeader, pDsDetail, I)

                    Case "RMTF"
                        Select Case pAction
                            Case "U"
                                Call cls21Hire.AddMemberTransaction(Val(GetDsValue(pDsDetail, "code", I)), "RECV", Val(GetDsValue(pDsDetail, "ValueBase", I)), GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "CostCode", I), GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsHeader, "Cheque"), GetDsValue(pDsHeader, "VoucherNumber"), Val(GetDsValue(pDsDetail, "WeekDays", I)), Val(GetDsValue(pDsDetail, "WeekEnd", I)))
                            Case "R"
                                cls00Connection.UpdateData("delete from m21MemberTrans where DocType = 'RECV' and RefSQLID=" & Val(GetDsValue(pDsDetail, "code", I)))
                        End Select

                    Case "PMTF"
                        Select Case pAction
                            Case "U"
                                Dim dsLength As New DataSet
                                dsLength = pGetTableFields("m18MemberActivity", vpConnStr)
                                Dim ClientID As String = Strings.Left(cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)), pGetFieldLength(dsLength, "ClientID"))
                                Dim ClientName As String = ""
                                Dim dsMember As New DataSet
                                dsMember = cls00Connection.getDataSet("select name from m18member where ID=N'" & ClientID & "'")
                                If RowCount(dsMember) > 0 Then
                                    ClientName = Strings.Left(cls00Regional.String_Filter(GetDsValue(dsMember, "Name")), pGetFieldLength(dsLength, "ClientName"))
                                End If
                                Dim sqlStr As String = "insert into m18MemberActivity(StaffID ,Staff,Type ,ClientID,ClientName ,dateActivity,TimeActivity ,Purpose ,Reference ,ModuleX )"
                                sqlStr = sqlStr & "VALUES(N'" & Strings.Left(cls00Regional.String_Filter(vpStaffId), pGetFieldLength(dsLength, "StaffID")) & "',N'" & Strings.Left(cls00Regional.String_Filter(vpStaffId), pGetFieldLength(dsLength, "Staff")) & "','MEMBER',N'" & ClientID & "',N'" & ClientName & "',convert(datetime,'" & Now.ToString("dd/MM/yyyy HH:mm") & "',103),'" & Now.ToString("HH:mm:ss") & "','MEMBER-FEE',N'" & Strings.Left(cls00Regional.String_Filter(GetDsValue(pDsHeader, "VoucherNumber")), pGetFieldLength(dsLength, "Reference")) & "','RECV')"
                                cls00Connection.UpdateData(sqlStr)
                            Case "R"
                                cls00Connection.UpdateData("delete from m18MemberActivity where Reference=N'" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "VoucherNumber")) & "' and ModuleX='RECV'")
                        End Select

                    Case "CONT"
                        Call cls03ContraMaster.ContraModule_Update(pDsHeader, pDsDetail, I, pAction, "RECV")

                    Case "BDLN"
                        Call cls05HP.VHP01_HPLNREL01_UPDATE(pAction, GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "SUBCODE", I), "RECV", GetDsValue(pDsDetail, "subtype", I), GetDsValue(pDsDetail, "VoucherNumber", I), CDate(GetDsValue(pDsHeader, "ReceiptDate")), Val(GetDsValue(pDsDetail, "ValueBase", I)),
                                                            GetDsValue(pDsDetail, "GST", I), Val(GetDsValue(pDsDetail, "GSTRATE", I)), Val(GetDsValue(pDsDetail, "GstBase", I)), Val(GetDsValue(pDsDetail, "AppliedBase", I)), GetDsValue(pDsDetail, "Description", I), GetDsValue(pDsDetail, "ItemCode", I))
                    Case "BDAV"
                        Call BDAV_UPDATE(pAction, GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "COSTCODE", I), GetDsValue(pDsDetail, "LedgerCode", I), GetDsValue(pDsDetail, "SubLedgerCode", I), GetDsValue(pDsDetail, "LedgerName", I), GetDsValue(pDsDetail, "Gst", I), GetDsValue(pDsDetail, "Currency", I), Val(GetDsValue(pDsDetail, "UnitOriginal", I)), GetDsValue(pDsDetail, "Description", I), GetDsValue(pDsDetail, "CODE", I), GetDsValue(pDsDetail, "Quantity", I))
                    Case "HPLN"
                        Call cls05HP.VHP01_HPLNREL01_UPDATE(pAction, GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "SUBCODE", I), "RECV", GetDsValue(pDsDetail, "subtype", I), GetDsValue(pDsDetail, "VoucherNumber", I), CDate(GetDsValue(pDsHeader, "ReceiptDate")), Val(GetDsValue(pDsDetail, "ValueBase", I)),
                                                            GetDsValue(pDsDetail, "GST", I), Val(GetDsValue(pDsDetail, "GSTRATE", I)), Val(GetDsValue(pDsDetail, "GstBase", I)), Val(GetDsValue(pDsDetail, "AppliedBase", I)), GetDsValue(pDsDetail, "Description", I), GetDsValue(pDsDetail, "ItemCode", I))
                    Case "HPCM"
                        Call cls05HP.VHP01_HPLNREL01_UPDATE(pAction, GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "SUBCODE", I), "RECV", GetDsValue(pDsDetail, "subtype", I), GetDsValue(pDsDetail, "VoucherNumber", I), CDate(GetDsValue(pDsHeader, "ReceiptDate")), Val(GetDsValue(pDsDetail, "ValueBase", I)),
                                                            GetDsValue(pDsDetail, "GST", I), Val(GetDsValue(pDsDetail, "GSTRATE", I)), Val(GetDsValue(pDsDetail, "GstBase", I)), Val(GetDsValue(pDsDetail, "AppliedBase", I)), GetDsValue(pDsDetail, "Description", I))
                    Case "PVOU"
                        Call PVOU_UPDATE(pAction, GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "ReceiptDate"), Val(GetDsValue(pDsDetail, "ValueBase", I)))

                    Case "DEPO"
                        If Val(GetDsValue(pDsDetail, "AppliedBase", I)) >= 0 And Val(GetDsValue(pDsDetail, "AppliedOriginal", I)) >= 0 Then
                            Call cls02Deposit.m02DepositTrans_DEPO_Update(pAction, GetDsValue(pDsDetail, "RefType", I), "RECV", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "ReceiptDate"), GetDsValue(pDsDetail, "Description", I), Val(GetDsValue(pDsDetail, "AppliedBase", I)), Val(GetDsValue(pDsDetail, "AppliedOriginal", I)), 0, 0, GetDsValue(pDsDetail, "Currency", I), Val(GetDsValue(pDsDetail, "Code", I)))
                        Else
                            Call cls02Deposit.m02DepositTrans_DEPO_Update(pAction, GetDsValue(pDsDetail, "RefType", I), "RECV", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "ReceiptDate"), GetDsValue(pDsDetail, "Description", I), 0, 0, -1 * Val(GetDsValue(pDsDetail, "AppliedBase", I)), -1 * Val(GetDsValue(pDsDetail, "AppliedOriginal", I)), GetDsValue(pDsDetail, "Currency", I), Val(GetDsValue(pDsDetail, "Code", I)))
                        End If
                        If GetDsValue(pDsHeader, "OrderNo") <> "" Then Call cls33IEats.pReCalDepositValueOnSO(GetDsValue(pDsHeader, "OrderNo"), vpConnStr)
                        Call cls02Deposit.m02Deposit_ReceiptAutoGenCreditNote(pAction, Val(GetDsValue(pDsDetail, "CODE", I)))

                    Case "DEPU"
                        Call cls02Deposit.m02Deposit_DEPU(pAction, GetDsValue(pDsHeader, "VoucherNumber"), Val(GetDsValue(pDsDetail, "Code", I)), "RECV")
                        Call cls02Deposit.m02DepositTrans_DEPO_Update(pAction, GetDsValue(pDsDetail, "RefType", I), "RECV", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "ReceiptDate"), GetDsValue(pDsDetail, "Description", I), Val(GetDsValue(pDsDetail, "AppliedBase", I)), Val(GetDsValue(pDsDetail, "AppliedOriginal", I)), 0, 0, GetDsValue(pDsDetail, "Currency", I), Val(GetDsValue(pDsDetail, "Code", I)))

                    Case "PPMS"
                        Select Case pAction.ToUpper
                            Case "U"
                                Call cls02Prepayment.PrePaymentTrans_Insert(GetDsValue(pDsDetail, "ItemCode", I), "RECV", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "ReceiptDate"), 0, Val(GetDsValue(pDsDetail, "ValueBase", I)), 0, GetDsValue(pDsDetail, "Description", I))
                                Call cls02Prepayment.PrePayment_CalBalance(GetDsValue(pDsDetail, "ItemCode", I))
                                Call cls02Prepayment.Prepayment_UpdateSTToS(GetDsValue(pDsDetail, "ItemCode", I))
                            Case "R"
                                cls00Connection.UpdateData("delete from  m02PrepaymentTrans where PrePaymentID=N'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "ItemCode", I)) & "' and DocType='RECV' and DocRef=N'" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "VoucherNumber")) & "' ")
                                Call cls02Prepayment.PrePayment_CalBalance(GetDsValue(pDsDetail, "ItemCode", I))
                                Call cls02Prepayment.Prepayment_UpdateSTToS(GetDsValue(pDsDetail, "ItemCode", I))
                        End Select

                End Select
            End With
        Catch ex As Exception
            Throw ex
            cls07Maintain.ErrorLog_Insert("RECV", 0, ex.Message, "Update_RECV", GetDsValue(pDsDetail, "RefType", I))
        End Try
    End Sub
    'finish
    Public Function PostStatus(ByVal pVoucherNumber As String) As String
        Dim strSql As String
        Dim dsTemp As DataSet

        PostStatus = ""
        Try
            strSql = "SELECT PostStatus FROM m02Recv WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' "
            dsTemp = cls00Connection.getDataSet(strSql, vpConnStr)
            If dsTemp.Tables(0).Rows.Count > 0 Then
                PostStatus = dsTemp.Tables(0).Rows(0)!PostStatus.ToString
            End If
            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z02Recv.PostStatus> " & ex.Message)
        End Try
    End Function

    'finish 
    ' Use a function to control the LedgerGroup Selection and can be share by other calling function
    Public Sub m02PayableDet_SelectLedgerGroup(ByRef pGroupID As String, ByRef pGrpDetID As String,
      ByRef pGrpDetStr As String, ByVal pLedgerCode As String, ByVal pSubLedgerCode As String)
        Try
            If vpMod0226 = True And cls02GL.COAGroupExist(pLedgerCode, pSubLedgerCode) = True Then
                ' Reset variables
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
                If pGroupID <> "" And cls02GL.COAGroupDetExist(pLedgerCode, pSubLedgerCode, pGroupID) = True Then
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
                pGroupID = ""
                pGrpDetID = ""
                pGrpDetStr = ""
            End If
        Catch ex As Exception
            MsgBox("<z02Sales.m02SalesDet_SelectLedgerGroup> " & ex.Message)
        End Try
    End Sub

    Public Function m02PayableDet_SUM(ByVal pVoucherNumber As String, ByVal pGst As String, ByVal pField As String) As Double
        Dim vDsTemp As New DataSet
        Dim vSql As String
        vSql = "SELECT SUM(" & pField & ") as A FROM m02PayableDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' "
        If pGst <> "" Then vSql = vSql & " AND GST = '" & pGst & "' "
        vDsTemp = cls00Connection.getDataSet(vSql, vpConnStr)
        If vDsTemp.Tables(0).Rows.Count > 0 Then
            m02PayableDet_SUM = Val(vDsTemp.Tables(0).Rows(0)!a.ToString)
        Else
            m02PayableDet_SUM = 0
        End If
        vDsTemp.Clear()
        vDsTemp.Dispose()
    End Function

    Public Sub Payable_RecalculateHeader_Payv_Jrnv(ByVal vVoucherNumber As String)
        Try
            Dim vDs02Payable As New DataSet

            Dim vSql As String

            'Payv Detail
            vSql = "UPDATE m02Payable SET PaymentBase = (SELECT SUM(A.ValueBase+A.GstBase) FROM m02PayvDet A, m02Payv B WHERE " &
                "A.VoucherNumber=B.VoucherNumber AND A.SubCode = 'APIN'  AND A.RefType = m02Payable.VoucherNumber AND " &
                "B.PostStatus = 'P' ) WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "' "
            If cls00Connection.UpdateData(vSql, vpConnStr) = False Then MsgBox("Recalculate update error !")

            vSql = "UPDATE m02Payable SET PaymentOriginal = (SELECT SUM(A.ValueOriginal+A.GstOriginal) FROM m02PayvDet A, m02Payv B WHERE " &
                "A.VoucherNumber=B.VoucherNumber AND A.SubCode = 'APIN' AND A.RefType = m02Payable.VoucherNumber AND " &
                "B.PostStatus = 'P' ) WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "' "
            If cls00Connection.UpdateData(vSql, vpConnStr) = False Then MsgBox("Recalculate update error !")

            'Jrnv Detail
            vSql = "UPDATE m02Payable SET DebitBase = (SELECT SUM(A.DebitBase-A.CreditBase) FROM m02JrnvDet A, m02Jrnv B WHERE " &
                "A.VoucherNumber=B.VoucherNumber AND A.Sub = 'APIN' AND A.RefType = m02Payable.VoucherNumber AND " &
                "B.PostStatus = 'P' ) WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "' "
            If cls00Connection.UpdateData(vSql, vpConnStr) = False Then MsgBox("Recalculate update error !")

            vSql = "UPDATE m02Payable SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', DebitOriginal = (SELECT SUM(A.DebitOriginal-A.CreditOriginal) FROM m02JrnvDet A, m02Jrnv B WHERE " &
                "A.VoucherNumber=B.VoucherNumber AND A.Sub = 'APIN' AND A.RefType = m02Payable.VoucherNumber AND " &
                "B.PostStatus = 'P' ) WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "' "
            If cls00Connection.UpdateData(vSql, vpConnStr) = False Then MsgBox("Recalculate update error !")


            With vDs02Payable
                vDs02Payable = cls00Connection.getDataSet("SELECT * FROM m02Payable WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "'", vpConnStr)
                If vDs02Payable.Tables(0).Rows.Count > 0 Then
                    Dim dblPaymentBase As Double, dblPaymentOriginal As Double, dblDebitBase As Double, dblDebitOriginal As Double
                    IIf(IsDBNull(vDs02Payable.Tables(0).Rows(0)!PaymentBase), dblPaymentBase = 0, dblPaymentBase = Val(vDs02Payable.Tables(0).Rows(0)!PaymentBase.ToString))
                    IIf(IsDBNull(vDs02Payable.Tables(0).Rows(0)!PaymentOriginal), dblPaymentOriginal = 0, dblPaymentOriginal = Val(vDs02Payable.Tables(0).Rows(0)!PaymentOriginal.ToString))
                    IIf(IsDBNull(vDs02Payable.Tables(0).Rows(0)!DebitBase), dblDebitBase = 0, dblDebitBase = Val(vDs02Payable.Tables(0).Rows(0)!DebitBase.ToString))
                    IIf(IsDBNull(vDs02Payable.Tables(0).Rows(0)!DebitOriginal), dblDebitOriginal = 0, dblDebitOriginal = Val(vDs02Payable.Tables(0).Rows(0)!DebitOriginal.ToString))
                    Dim dblPaidBase As Double, dblPaidOriginal As Double, dblBalanceBase As Double, dblBalanceOriginal As Double
                    dblPaidBase = dblPaymentBase + dblDebitBase
                    dblPaidOriginal = dblPaymentOriginal + dblDebitOriginal

                    dblBalanceBase = Val(vDs02Payable.Tables(0).Rows(0)!ValueBase.ToString) + Val(vDs02Payable.Tables(0).Rows(0)!GSTBase.ToString) - dblDebitBase - dblPaymentBase ' - !ExchangePL
                    dblBalanceOriginal = Val(vDs02Payable.Tables(0).Rows(0)!ValueOriginal.ToString) + Val(vDs02Payable.Tables(0).Rows(0)!GSTOriginal.ToString) - dblDebitOriginal - dblPaymentOriginal
                    Dim dblAppliedBase As Double, dblAppliedOriginal As Double
                    dblAppliedBase = Val(vDs02Payable.Tables(0).Rows(0)!ValueBase.ToString) + Val(vDs02Payable.Tables(0).Rows(0)!GSTBase.ToString)
                    dblAppliedOriginal = Val(vDs02Payable.Tables(0).Rows(0)!ValueOriginal.ToString) + Val(vDs02Payable.Tables(0).Rows(0)!GSTOriginal.ToString)
                    Dim StrPaidStatus As String
                    If Val(vDs02Payable.Tables(0).Rows(0)!BalanceOriginal.ToString) = 0 Then
                        StrPaidStatus = "Y"
                    Else
                        StrPaidStatus = "N"
                    End If
                    Dim updatesql As String = "update m02Payable set WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', " _
                                                                  & "PaymentBase=" & dblPaymentBase & ",PaymentOriginal=" & dblPaymentOriginal & "," _
                                                                  & "DebitBase=" & dblDebitBase & ",DebitOriginal=" & dblDebitOriginal & "," _
                                                                  & "PaidBase=" & dblPaidBase & ",PaidOriginal=" & dblPaidOriginal & "," _
                                                                  & "BalanceBase=" & dblBalanceBase & ",BalanceOriginal=" & dblBalanceOriginal & "," _
                                                                  & "AppliedBase=" & dblAppliedBase & ",AppliedOriginal=" & dblAppliedOriginal & "," _
                                                                  & "PaidStatus='" & StrPaidStatus & "' where code =" & Val(cls00Regional.String_Filter(vDs02Payable.Tables(0).Rows(0)!code.ToString)) & " "
                    If cls00Connection.UpdateData(updatesql, vpConnStr) = False Then MsgBox("update m02Payable error!")
                End If
            End With
            vDs02Payable.Clear() : vDs02Payable.Dispose()
            ' Recalculate Project - Sub Contract module's Po Paid and Po Balance value
            If vpMod1201 And vpMod1209 Then ' Only when project and subcontract modules are enabled
                Call cls12Project.m12SubContract_Recal_PoPaid(vVoucherNumber)
            End If

        Catch ex As Exception
            MsgBox("<z02Payable.Payable_RecalculateHeader_Payv_Jrnv> " & ex.Message)
        End Try
    End Sub

    Public Sub Payable_RecalculateHeader_Payv_Jrnv_ExGl(ByVal vVoucherNumber As String)
        Try
            Dim vRs02Payable As New DataSet
            Dim vSql As String

            'Payv Detail
            vSql = "UPDATE m02Payable SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', PayvExGl = (SELECT SUM(A.ValueBase+A.GstBase) FROM m02PayvDet A, m02Payv B WHERE " &
                "A.VoucherNumber=B.VoucherNumber AND A.SubCode = 'APEX' AND A.RefType = m02Payable.VoucherNumber AND " &
                "B.PostStatus = 'P' ) WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "' "
            If cls00Connection.UpdateData(vSql, vpConnStr) = False Then MsgBox("update m02Payable error!")

            vSql = "UPDATE m02Payable SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', PayvExGl = 0 WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "' " &
                "AND PayvExGl IS NULL "
            If cls00Connection.UpdateData(vSql, vpConnStr) = False Then MsgBox("update m02Payable error!")

        Catch ex As Exception
            MsgBox("<z02Payable.Payable_RecalculateHeader_Payv_Jrnv_ExGl> " & ex.Message)
        End Try
    End Sub

    Public Function PgetMIESexrate(ByVal vouchernumber As String) As Double
        PgetMIESexrate = 0
        Try
            Dim vDs As New DataSet
            vDs = cls00Connection.getDataSet("select MIESexrate from m02payable where vouchernumber='" & cls00Regional.String_Filter(vouchernumber) & "'", vpConnStr)
            If vDs.Tables(0).Rows.Count > 0 Then
                PgetMIESexrate = CDbl(Val(vDs.Tables(0).Rows(0)!MIESexrate.ToString))
            End If
            vDs.Clear()
            vDs.Dispose()
        Catch ex As Exception
            MsgBox("<z02Payable.PgetMIESexrate> " & ex.Message)
        End Try
    End Function
    'finish
    Function m02RecvDist_RefType(ByVal pVoucherNumber As String) As String
        m02RecvDist_RefType = ""
        Try
            Dim vDsTemp As New DataSet
            vDsTemp = cls00Connection.getDataSet("SELECT RefType FROM m02RecvDet WHERE " &
                "VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' AND (SubCode='HPHI' Or Subcode='HPHS') ", vpConnStr)
            If vDsTemp.Tables(0).Rows.Count <= 0 Then
                m02RecvDist_RefType = ""
            Else
                m02RecvDist_RefType = vDsTemp.Tables(0).Rows(0)!RefType.ToString
            End If
            vDsTemp.Clear()
            vDsTemp.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    'finish
    Function m02Recv_BankStatus(ByVal pVoucherNumber As String) As String
        m02Recv_BankStatus = ""
        Try
            Dim vDsTemp As New DataSet
            vDsTemp = cls00Connection.getDataSet("SELECT BankStatus FROM m02Recv WHERE " &
                "VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' ", vpConnStr)
            If vDsTemp.Tables(0).Rows.Count <= 0 Then
                m02Recv_BankStatus = ""
            Else
                m02Recv_BankStatus = vDsTemp.Tables(0).Rows(0)!BankStatus.ToString
            End If
            vDsTemp.Clear()
            vDsTemp.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    'finish
    Private Function pNotesLookup(ByVal IDCodeAcc As String, ByVal IDType As String) As Integer
        Try
            Dim vDsTemp As New DataSet
            pNotesLookup = -1   'default error

            If IDCodeAcc = "" Or IDType = "" Then
                Exit Function
            End If
            If IDType = "COMPANY" Then
                If vppRecvCompanyMemo <> "Y" Then   'parameter must be set
                    Exit Function
                End If
            ElseIf IDType = "PERSON" Then
                If vppRecvPersonMemo <> "Y" Then    'parameter must be set
                    Exit Function
                End If
            Else
                Exit Function
            End If

            vDsTemp = cls00Connection.getDataSet("SELECT * FROM m01Notes WHERE 1=1 AND KeyModule = '" & Trim(IDType) &
                    "' AND Keyfield = '" & Trim(IDCodeAcc) &
                    "' AND CustCode = '" & Trim(IDCodeAcc) &
                    "' AND Notes<>''", vpConnStr)
            If vDsTemp.Tables(0).Rows.Count <= 0 Then
                pNotesLookup = 0    'note not found
                Exit Function
            Else
                pNotesLookup = 1    'note found
            End If

            vpSearchItem1 = IDType    'COMPANY/PERSON
            vpSearchItem2 = IDCodeAcc & ""
            vpSearchItem3 = IDType & ""
            vpSearchItem4 = IDCodeAcc & ""

            cls00Regional.ClearAllSearchItems()

            vDsTemp.Clear()
            vDsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z02Recv.pNotesLookup> " & ex.Message)
            pNotesLookup = -1
        End Try
    End Function    'End pNotesLookup()
    'finish
    Public Sub Print_Recv(ByVal pVouchernumber As String)
        Try
            Dim vDs02RecvDet As New DataSet, vVoucherNumber As String, vHaveDist As Boolean, strReport As String, vStatus As String
            Dim vDs02Recv As New DataSet
            vVoucherNumber = pVouchernumber
            vDs02Recv = cls00Connection.getDataSet("SELECT * FROM m02Recv WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "' ")
            If RowCount(vDs02Recv) <= 0 Then Exit Sub
            vDs02RecvDet = cls00Connection.getDataSet("SELECT * FROM m02RecvDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "' ", vpConnStr)

            If vDs02RecvDet.Tables(0).Rows.Count > 0 Then
                vHaveDist = True
            Else
                vHaveDist = False
            End If

            If vHaveDist Then
                strReport = "\02RECV00.RPT"
            Else
                strReport = "\02RECV001.RPT"
            End If

            ' Initialize Table Logon Info for crystal report
            If cls00Common.Report_Init(vpReportDocument, strReport) = False Then Exit Sub

            If vppRecvPrintOpen = "N" Then          ' Parameter,  Printing for open receipt is not allowed
                If vpSec0206PrintOpen = False Then  ' Security of Printing for open receipt is disabled
                    Dim LSmsg As String
                    LSmsg = ""

                    If vHaveDist = True Then
                        If GetDsValue(vDs02Recv, "BankStatus") <> "B" Then
                            LSmsg = "The receipt is not BANKED IN!"
                        ElseIf GetDsValue(vDs02Recv, "PostStatus") <> "P" Then
                            LSmsg = "The receipt is not UPDATED!"
                        End If
                    Else
                        If GetDsValue(vDs02Recv, "BankStatus") <> "B" Then
                            LSmsg = "The receipt is not BANKED IN!"
                        End If
                    End If

                    If LSmsg <> "" Then
                        MsgBox(LSmsg, vbCritical)
                        Exit Sub
                    End If
                End If
            End If

            vStatus = ""

            If GetDsValue(vDs02Recv, "PostStatus") = "V" Then
                vStatus = "V O I D !"
            Else
                If Val(GetDsValue(vDs02Recv, "BaseAmount")) <> Val(GetDsValue(vDs02Recv, "AppliedBase")) Then
                    vStatus = "O U T  O F  B A L A N C E !"
                End If
            End If

            vpReportDocument.SetParameterValue("pStatus", vStatus)
            vpReportDocument.SetParameterValue("pCompanyRoc", vppCompanyRoc)
            If vHaveDist Then vpReportDocument.SetParameterValue("pGstSrRate", vppGstSrRate)
            vpReportDocument.SetParameterValue("pVoucherNumber", vVoucherNumber)
            vpReportDocument.SetParameterValue("pGstRegNos", vppGstRegNos)
            vDs02Recv.Clear() : vDs02Recv.Dispose()
            vDs02RecvDet.Clear() : vDs02RecvDet.Dispose()

            If vppRptRecvSize <> "" Then
                Dim oPS As New Drawing.Printing.PrinterSettings
                Dim docToPrint As New Drawing.Printing.PrintDocument
                docToPrint.PrinterSettings.PrinterName = oPS.PrinterName
                For i = 0 To docToPrint.PrinterSettings.PaperSizes.Count - 1
                    If docToPrint.PrinterSettings.PaperSizes(i).PaperName.ToUpper = vppRptRecvSize.ToUpper Then
                        vpReportDocument.PrintOptions.PaperSize = docToPrint.PrinterSettings.PaperSizes(i).RawKind
                        Exit For
                    End If
                Next
            End If

            If vppRptRECVPreview = "N" Then
                vpReportDocument.PrintToPrinter(1, False, 0, 0)
                MsgBox("Print Successful")
            Else
                If vppRptRecvSize <> "" Then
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
                    F00REPORT.ShowDialog()
                Else
                    Dim F00REPORT As New F00REPORT
                    F00REPORT.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source

                    F00REPORT.ShowDialog() ' Print report in Crystal Report Viewer
                    vpReportDocument.Close()
                End If
            End If

        Catch ex As Exception
            MsgBox("<f02Recv.btnPrint_Click> " & ex.Message)
        End Try
    End Sub
    'finish
    Public Sub Print_Recv_UnDepositedFund_BatchNo(ByVal pBatchNo As String)
        Try
            Dim strReport As String
            strReport = "\02RECV_UnDepositedFund_BatchNo.RPT"
            If cls00Common.Report_Init(vpReportDocument, strReport) = False Then Exit Sub
            vpReportDocument.SetParameterValue("pBatchNo", pBatchNo)
            Dim Printing As New F00REPORT
            Printing.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source
            Printing.ShowDialog() ' Print report in Crystal Report Viewer
            vpReportDocument.Close()
        Catch ex As Exception
            MsgBox("<f02Recv.Print_Recv_UnDepositedFund_BatchNo> " & ex.Message)
        End Try
    End Sub
    'finish
    Public Sub VHP01_HPTRAN01_UPDATE(ByVal TYPE As String, ByVal vCHQ_NO As String, ByVal vCHQ_DT As String, ByVal vRec_No As String, ByVal vHP_ac As String, ByVal vPaymentType As String,
                                     ByVal vJournal_No As String, ByVal vAction As String, ByVal vDue_Dt As String, ByVal vInsNumb As Double, ByVal vInsPaid As Double, ByVal vLte_Pct As Double,
                                     ByVal vLte_Due As Double, ByVal vLte_Pd As Double, ByVal vInstAmt As Double, ByVal vBalance As Double, ByVal vPost_Due As Double, ByVal vPost_Pd As Double,
                                     ByVal vTotal As Double, ByVal vfla_ppd As Double, ByVal vfla_ipd As Double, ByVal vr78_ppd As Double, ByVal vr78_ipd As Double, ByVal vinst_due As Double,
                                     ByVal vinsFrom As Double, ByVal vinsTo As Double, ByVal vAddChgsPd As Double, ByVal vProcessFee As Double, ByVal vEntryStaff As String, ByVal vEntryDate As String,
                                     ByVal vLastAddEditStaff As String, ByVal vLastAddEditDate As String, ByVal vAddnLateSvcChg As Double, ByVal vRemarks As String, ByVal vReceiptType As String,
                                     ByVal vReceiptID As String, ByVal vReceiptName As String, ByVal vSc4_dt As String, ByVal vSC4_EXPDT As String, ByVal vRepolet_dt As String, ByVal vRepo_dt As String,
                                     ByVal vSc5_dt As String, ByVal vSC5_EXPDT As String, LNLateChargesDue As Double, LNbal_lteDue As Double, LNTotalLateChargesOverDue As Double, LNReminderFeeDue As Double,
                                     LNSch4FeeDue As Double, LNSch5FeeDue As Double, LNFinalLetterFeeDue As Double, LNWarningLet_feeDue As Double, LNRepoSearchFeeDue As Double, LNFee2ChargesDue As Double,
                                     LNTotalLateChargesDue As Double, LNAddnSvcChargesDue As Double, LNGIROFeeDue As Double, LNChqFeeDue As Double, LNTotalAddnSvcChargesDue As Double, LNTotalPayableDue As Double,
                                     LNLateChargesPD As Double, LNbal_ltePD As Double, LNTotalLateChargesOverPD As Double, LNReminderFeePD As Double, LNSch4FeePD As Double, LNSch5FeePD As Double,
                                     LNFinalLetterFeePD As Double, LNWarningLet_feePD As Double, LNRepoSearchFeePD As Double, LNFee2ChargesPD As Double, LNTotalLateChargesPD As Double, LNAddnSvcChargesPD As Double,
                                     LNGIROFeePD As Double, LNChqFeePD As Double, LNTotalAddnSvcChargesPD As Double, LNTotalPayablePD As Double, Optional ByVal SETTLE_AMT As Double = vbNull,
                                     Optional CheqRtrnSourceID As Double = 0, Optional ByVal pAddBackInt As Decimal = 0, Optional ByVal rebate As Decimal = 0)
        Dim vRsStr As String, vCash_Pd As Double, vChq_Pd As Double
        Dim vPay_Type As String

        If vAction = "R" Then
            vRsStr = "DELETE FROM HPTRAN01 WHERE Rec_No = '" & vRec_No & "' "
        Else
            vPay_Type = "IN" 'IN - INSTALMENT
            If cls05HP.VHP01_HPMAST01_HPAC_Exist(vHP_ac) = True Then
                Dim ds As New DataSet
                ds = cls00Connection.getDataSetZW("SELECT * FROM HPMAST01 WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "'")
                If CheqRtrnSourceID = 0 Then
                    If Val(GetDsValue(ds, "no_ins")) = vinsTo Then
                        vPay_Type = "SE" 'SE - SETTLEMENT
                    End If
                Else
                    If Val(GetDsValue(ds, "no_ins")) = vinsFrom Then
                        vPay_Type = "SE" 'SE - SETTLEMENT
                    End If
                End If

                ds.Clear()
                ds.Dispose()
            End If

            vHP_ac = cls00Regional.String_Filter(vHP_ac)
            vRec_No = cls00Regional.String_Filter(vRec_No)
            vJournal_No = cls00Regional.String_Filter(vJournal_No)


            Dim DsRecv As New DataSet
            DsRecv = cls00Connection.getDataSet("select paymenttype,cheque,appliedbase from m02recv where vouchernumber='" & vJournal_No & "'")
            If cls05HP.IsReturnCheque(Val(GetDsValue(DsRecv, "appliedbase")), GetDsValue(DsRecv, "cheque")) Then
                If UCase(GetDsValue(DsRecv, "paymenttype")).Trim = "GIRO" Then
                    vAddnLateSvcChg = vAddnLateSvcChg + LNGIROFeeDue
                ElseIf UCase(GetDsValue(DsRecv, "paymenttype")).Trim = "CHEQUE" Then
                    vAddnLateSvcChg = vAddnLateSvcChg + LNChqFeeDue
                End If
            End If

            DsRecv.Clear()
            DsRecv.Dispose()

            If vPaymentType = "CASH" Then
                vCHQ_NO = cls00Regional.String_Filter(vCHQ_NO)
                vCash_Pd = vTotal
                vChq_Pd = 0
            Else
                vCHQ_NO = cls00Regional.String_Filter(vCHQ_NO)
                vCash_Pd = 0
                vChq_Pd = vTotal
            End If

            If IsDate(vDue_Dt) Then
                vDue_Dt = " CONVERT(DateTime,'" & Format(CDate(vDue_Dt), "dd/MM/yyyy") & "',103) "
            Else
                vDue_Dt = " NULL "
            End If
            vCHQ_DT = " CONVERT(DateTime,'" & Format(CDate(vCHQ_DT), "dd/MM/yyyy") & "',103) "

            vinst_due = ReCalculate_Ins_due(vHP_ac, vInsNumb, vInsPaid)

            vRsStr = "INSERT INTO hptran01 " _
            & "(hp_ac,rec_no,journal_no,due_dt,rec_dt,pay_type,insnumb,inspaid,lte_pct,lte_due,lte_pd,instamt,cash_pd,chq_pd,chq_no,balance,post_due,post_pd,fla_ppd,fla_ipd,r78_ppd,r78_ipd,bounce,inst_due,bankin_dt,insFrom,insTo,AddChgsPd,ProcessFee,EntryStaff,EntryDate,LastAddEditStaff,LastAddEditDate,AddnLateSvcChg,Remark,ReceiptType,ReceiptID,ReceiptName,Sc4_dt,SC4_EXPDT,Repolet_dt,Repo_dt,Sc5_dt,SC5_EXPDT, " &
                 "LateChargesDue,bal_lteDue,TotalLateChargesOverDue,ReminderFeeDue,Sch4FeeDue,Sch5FeeDue,FinalLetterFeeDue,WarningLet_feeDue,RepoSearchFeeDue,Fee2ChargesDue,TotalLateChargesDue,AddnSvcChargesDue,GIROFeeDue,ChqFeeDue,TotalAddnSvcChargesDue,TotalPayableDue," &
                 "LateChargesPD,bal_ltePD,TotalLateChargesOverPD,ReminderFeePD,Sch4FeePD,Sch5FeePD,FinalLetterFeePD,WarningLet_feePD,RepoSearchFeePD,Fee2ChargesPD,TotalLateChargesPD,AddnSvcChargesPD,GIROFeePD,ChqFeePD,TotalAddnSvcChargesPD,TotalPayablePD, PaymentType, " &
                 "WebFlowFrom, WebFlowTo, WebEditSource, WebLastEditDevice, FlowFrom, FlowTo, EditSource, LastEditDevice, WebCreateDeviceID, WebCreateSource, CreateDeviceID, CreateSource, AddBackInt, Rebate "
            If SETTLE_AMT <> vbNull Then
                vRsStr = vRsStr & ",SETTLE_AMT "
            End If
            vRsStr = vRsStr & ") VALUES "
            vRsStr = vRsStr & " ('" & vHP_ac & "','" & vRec_No & "','" & vJournal_No & "'," & vDue_Dt & "," & vCHQ_DT & ",'" & vPay_Type & "'," & vInsNumb & "," & vInsPaid & "," & vLte_Pct & "," & vLte_Due & "," & vLte_Pd & "," & vInstAmt & "," & vCash_Pd & "," & vChq_Pd & ",'" & vCHQ_NO & "'," & vBalance & "," & vPost_Due & "," & vPost_Pd & "," & vfla_ppd & "," & vfla_ipd & "," & vr78_ppd & "," & vr78_ipd & ",''," & vinst_due & "," & vCHQ_DT & "," & vinsFrom & "," & vinsTo & "," & vAddChgsPd & "," & vProcessFee & ",'" & cls00Regional.String_Filter(vEntryStaff) & "',CONVERT(DATETIME,'" & vEntryDate & "', 103),'" & cls00Regional.String_Filter(vpStaffId) & "',GetDate()," & vAddnLateSvcChg & ",'" & cls00Regional.String_Filter(vRemarks) & "','" & cls00Regional.String_Filter(vReceiptType) & "','" & cls00Regional.String_Filter(vReceiptID) & "','" & cls00Regional.String_Filter(vReceiptName) & "'," & cls00Regional.String_SQLDate(vSc4_dt) & "," & cls00Regional.String_SQLDate(vSC4_EXPDT) & "," & cls00Regional.String_SQLDate(vRepolet_dt) & "," & cls00Regional.String_SQLDate(vRepo_dt) & "," & cls00Regional.String_SQLDate(vSc5_dt) & "," & cls00Regional.String_SQLDate(vSC5_EXPDT) &
                                            "," & LNLateChargesDue & " ," & LNbal_lteDue & "," & LNTotalLateChargesOverDue & ", " & LNReminderFeeDue & "," & LNSch4FeeDue & " ," & LNSch5FeeDue & "," & LNFinalLetterFeeDue & "," & LNWarningLet_feeDue & "," & LNRepoSearchFeeDue & "," & LNFee2ChargesDue & "," & LNTotalLateChargesDue & "," & LNAddnSvcChargesDue & "," & LNGIROFeeDue & "," & LNChqFeeDue & "," & LNTotalAddnSvcChargesDue & "," & LNTotalPayableDue & "  " &
                                            "," & LNLateChargesPD & " ," & LNbal_ltePD & "," & LNTotalLateChargesOverPD & ", " & LNReminderFeePD & "," & LNSch4FeePD & " ," & LNSch5FeePD & "," & LNFinalLetterFeePD & "," & LNWarningLet_feePD & "," & LNRepoSearchFeePD & "," & LNFee2ChargesPD & "," & LNTotalLateChargesPD & "," & LNAddnSvcChargesPD & "," & LNGIROFeePD & "," & LNChqFeePD & "," & LNTotalAddnSvcChargesPD & "," & LNTotalPayablePD & ", '" & vPaymentType & "', " &
                                            "'ZS', 'ZS', 'ZS', '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', 'ZS', 'ZS', 'ZS', '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "','" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', 'ZS','" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', 'ZS'," & pAddBackInt & ", " & rebate
            If SETTLE_AMT <> vbNull Then
                vRsStr = vRsStr & ", " & SETTLE_AMT
            End If
            vRsStr = vRsStr & " ) "

        End If
        If cls00Connection.UpdateDataZW(vRsStr) = False Then
            Throw New Exception("Insert into transaction error !")
        End If

        Call VHP01_HPMAST01_Update(vHP_ac, TYPE, vAction)
        Call ReCalculate_Hpmast01_Update(vHP_ac, TYPE)
    End Sub
    'finish
    Sub VHP01_HPMAST01_Update(ByVal vHP_ac As String, ByVal TYPE As String, ByVal vAction As String)
        Dim vRsStr As String = ""
        cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET tot_inspd = (SELECT SUM(instamt) FROM HPTRAN01 WHERE HP_AC = HPMAST01.HP_AC),KFFrom='ZS',KFTo='ZS' WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' ")
        cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET tot_inspd = 0 WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' AND tot_inspd IS NULL ")

        cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET no_inspd = (SELECT SUM(insnumb) FROM HPTRAN01 WHERE HP_AC = HPMAST01.HP_AC) WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' ")
        cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET no_inspd = 0 WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' AND no_inspd IS NULL ")
        cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET lst_insdt = (SELECT MAX(rec_dt) FROM HPTRAN01 WHERE HP_AC = HPMAST01.HP_AC) WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' ")
        cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET bal_lte = (SELECT SUM(lte_due-lte_pd) FROM HPTRAN01 WHERE HP_AC = HPMAST01.HP_AC) WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' ")
        cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET bal_lte = 0 WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' AND bal_lte IS NULL ")
        cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET bal_post = (SELECT SUM(post_due-post_pd) FROM HPTRAN01 WHERE HP_AC = HPMAST01.HP_AC) WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' ")
        cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET bal_post = 0 WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' AND bal_post IS NULL ")

        cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET tot_ltepd = (SELECT SUM(lte_pd) FROM HPTRAN01 WHERE HP_AC = HPMAST01.HP_AC) WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' ")
        cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET tot_ltepd = 0 WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' AND tot_ltepd IS NULL ")

        cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET tot_postpd = (SELECT SUM(post_pd) FROM HPTRAN01 WHERE HP_AC = HPMAST01.HP_AC) WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' ")
        cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET tot_postpd = 0 WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' AND tot_postpd IS NULL ")

        cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET tot_flappd = (SELECT SUM(fla_ppd) FROM HPTRAN01 WHERE HP_AC = HPMAST01.HP_AC) WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' ")
        cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET tot_flappd = 0 WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' AND tot_flappd IS NULL ")

        cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET tot_flaipd = (SELECT SUM(fla_ipd) FROM HPTRAN01 WHERE HP_AC = HPMAST01.HP_AC) WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' ")
        cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET tot_flaipd = 0 WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' AND tot_flaipd IS NULL ")

        cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET tot_r78ppd = (SELECT SUM(r78_ppd) FROM HPTRAN01 WHERE HP_AC = HPMAST01.HP_AC) WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' ")
        cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET tot_r78ppd = 0 WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' AND tot_r78ppd IS NULL ")

        cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET tot_r78ipd = (SELECT SUM(r78_ipd) FROM HPTRAN01 WHERE HP_AC = HPMAST01.HP_AC) WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' ")
        cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET tot_r78ipd = 0 WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' AND tot_r78ipd IS NULL ")


        If cls05HP.VHP01_HPMAST01_HPAC_Exist(vHP_ac) = True Then
            Dim MDnxt_insdt As Date
            '--due to use 1st due date, take out adv_pmt from formula
            Dim ds As New DataSet
            ds = cls00Connection.getDataSetZW("SELECT * FROM HPMAST01 WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "'")
            MDnxt_insdt = cls05ZWheels.VHP88_P0calday(CDate(GetDsValue(ds, "Due_1st")), Val(GetDsValue(ds, "no_inspd")), IIf(Val(GetDsValue(ds, "ins_day")) = 0, 1, Val(GetDsValue(ds, "ins_day"))))
            ds.Clear() : ds.Dispose()


            cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET nxt_insdt=CONVERT(DateTime,'" & Format(CDate(MDnxt_insdt), "dd/MM/yyyy") & "',103) WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' ")
            If (TYPE = "HPHS" Or TYPE = "MLSE") And vAction = "U" Then
                cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET nxt_insdt=null WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' ")
            ElseIf (TYPE = "HPHI" Or TYPE = "MLIN") And vAction = "U" Then
                cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET nxt_insdt=null WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' AND no_inspd=No_ins ")
            End If
        End If

        cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "' WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "'")
    End Sub
    'finish
    Sub ReCalculate_Hpmast01_Update(ByVal vHP_ac As String, ByVal TYPE As String)
        Dim Rstemp As New DataSet
        Dim CalculateStr As String
        CalculateStr = ""
        With Rstemp

            Rstemp = cls00Connection.getDataSetZW("SELECT no_ins,no_inspd,fst_ins,ins_amt,lst_ins,tot_inspd FROM HPMAST01 WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "'")
            If RowCount(Rstemp) > 0 Then
                If TYPE = "HPHS" Or TYPE = "MLSE" Then '[CHENGWENKAI]ST201304-149 1042 23042013 ADD MLSE
                    CalculateStr = " Update HPMAST01 SET bal_ins = 0 WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' "
                Else
                    If Val(GetDsValue(Rstemp, "no_inspd")) = 1 Then 'First
                        CalculateStr = " Update HPMAST01 SET bal_ins = fst_ins - tot_inspd  WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' "
                    ElseIf Val(GetDsValue(Rstemp, "no_inspd")) = Val(GetDsValue(Rstemp, "no_ins")) Then 'last
                        CalculateStr = " Update HPMAST01 SET bal_ins = ((no_inspd-2) * ins_amt + fst_ins + lst_ins - tot_inspd )  WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' "
                    ElseIf Val(GetDsValue(Rstemp, "no_inspd")) = 0 Then 'zero
                        CalculateStr = " Update HPMAST01 SET bal_ins =  (-1) * tot_inspd WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' "
                    Else 'middle
                        CalculateStr = " Update HPMAST01 SET bal_ins = ((no_inspd-1) * ins_amt + fst_ins - tot_inspd )  WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' "
                    End If
                End If
            End If
        End With
        Rstemp.Clear() : Rstemp.Dispose()

        If CalculateStr <> "" Then

            cls00Connection.UpdateDataZW(CalculateStr)
            cls00Connection.UpdateDataZW(" Update HPMAST01 SET  KFFrom='ZS',KFTo='ZS' WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' ")
            cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET bal_ins = 0 WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' AND bal_ins IS NULL ")
        End If
        CalculateStr = ""
    End Sub
    'finish
    Function ReCalculate_Ins_due(ByVal vHP_ac As String, ByVal vInsNumb As Double, ByVal vInsPaid As Double) As Double
        ReCalculate_Ins_due = 0
        Dim Rstemp As New DataSet
        Rstemp = cls00Connection.getDataSetZW("SELECT no_ins,no_inspd,fst_ins,ins_amt,lst_ins,tot_inspd FROM HPMAST01 WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "'")
        If RowCount(Rstemp) > 0 Then
            If vInsPaid = Val(GetDsValue(Rstemp, "no_ins")) Then  'last
                ReCalculate_Ins_due = Val(GetDsValue(Rstemp, "fst_ins")) + (Val(GetDsValue(Rstemp, "ins_amt")) * (vInsNumb - 2)) + Val(GetDsValue(Rstemp, "lst_ins"))
            ElseIf vInsPaid - vInsNumb <> Val(GetDsValue(Rstemp, "no_ins")) And vInsPaid <> 1 Then 'middle
                ReCalculate_Ins_due = Val(GetDsValue(Rstemp, "fst_ins")) + (Val(GetDsValue(Rstemp, "ins_amt")) * (vInsNumb - 1))
            ElseIf vInsPaid - vInsNumb = 0 And vInsPaid <> 1 Then 'zero
                ReCalculate_Ins_due = 0
            ElseIf vInsPaid = 1 Then 'first
                ReCalculate_Ins_due = Val(GetDsValue(Rstemp, "fst_ins")) + (Val(GetDsValue(Rstemp, "ins_amt")) * (vInsNumb - 1))
            End If
        End If
        Rstemp.Clear() : Rstemp.Dispose()
    End Function
    'finish
    Sub vhp01_HPMAST01_Close(ByVal TYPE As String, ByVal vHP_ac As String, ByVal vAc_Status As String, ByVal vProfLoss As Double, ByVal vSetlte_pd As Double,
            ByVal vMisc_pd As Double, ByVal vSet_type As String, ByVal vSet_dt As String, ByVal vLte_status As String,
            ByVal vRebate As Double, ByVal vSet_by As String, ByVal vSet_Amt As Double, ByVal vSet_AmtPd As Double,
            ByVal vRebate_Mth As Integer, ByVal vProcessFee As Double, ByVal vProcessFeePct As Double, ByVal vCommission As Double, ByVal vAdminfee As Double, ByVal vRepo_fee As Double, ByVal vStorefee As Double, ByVal vInsurfee As Double, ByVal AddChgsPd As Decimal, ByVal vAction As String, ByVal vCompulsoryClose As String, Optional ByVal vReturnCheque As Boolean = False)

        If IsDate(vSet_dt) AndAlso Not vReturnCheque Then
            vSet_dt = " CONVERT(DateTime,'" & Format(CDate(vSet_dt), "dd/MM/yyyy") & "', 103) "
        Else
            vSet_dt = " NULL "
        End If

        If (TYPE = "HPHS" Or TYPE = "MLSE") And vAction = "U" Then
            Dim Misc_pd As Decimal = vMisc_pd

            cls00Connection.UpdateDataZW("UPDATE HpMast01 SET KFFrom='ZS',KFTo='ZS',Ac_Status = '" & IIf(vReturnCheque = True, "O", vAc_Status) & "'," &
            "Set_By='" & cls00Regional.String_Filter(vSet_by) & "', ProfLoss = " & vProfLoss &
            ", Misc_Pd = " & Misc_pd & ", Set_Type = '" & vSet_type & "', Set_Status = '" & vSet_type & "'," &
            "Set_Amt=" & vSet_Amt & ",Set_AmtPd=" & vSet_AmtPd & ",setlte_pd=" & vSetlte_pd & ",Rebate_Mth=" & vRebate_Mth & ",Comm_Pd=" & vCommission & ",Admin_Pd=" & vAdminfee & ",Repo_fee=" & vRepo_fee & ",storefee=" & vStorefee & ",Insurfee=" & vInsurfee & ", " &
            "Set_Dt = " & vSet_dt & ", Lte_Status = '" & vLte_status & "', Rebate = " & vRebate & IIf(vReturnCheque, "", ",ProcessFee=" & vProcessFee & ",ProcessFeePct=" & vProcessFeePct & " ") &
            " WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' ")
        Else
            If (UCase(vCompulsoryClose) = "Y" Or UCase(vCompulsoryClose) = "N") And vAction = "U" Then
                If UCase(vCompulsoryClose) = "Y" Then
                    ' Update HP Master for Closed HP
                    cls00Connection.UpdateDataZW("UPDATE HpMast01 SET KFFrom='ZS',KFTo='ZS',Ac_Status = '" & vAc_Status & "',Set_By='" & cls00Regional.String_Filter(vSet_by) & "', ProfLoss = " & vProfLoss &
                        ", Misc_Pd = " & vMisc_pd & ", Set_Type = '" & vSet_type & "', Set_Status = '" & vSet_type & "',Set_Amt=" & vSet_Amt & ",Set_AmtPd=" & vSet_AmtPd & ",setlte_pd=" & vSetlte_pd & ",Rebate_Mth=" & vRebate_Mth & ",Comm_Pd=" & vCommission & ",Admin_Pd=" & vAdminfee & ",Repo_fee=" & vRepo_fee & ",storefee=" & vStorefee & ",Insurfee=" & vInsurfee & ", " &
                        "Set_Dt = " & vSet_dt & ", Lte_Status = '" & vLte_status & "', Rebate = " & vRebate & ",ProcessFee=" & vProcessFee & ",ProcessFeePct=" & vProcessFeePct & " WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' ")
                End If
                If UCase(vCompulsoryClose) = "N" Then
                    cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET KFFrom='ZS',KFTo='ZS',Ac_Status ='O',ProfLoss = 0, Misc_Pd = 0, Set_Type = '', Set_Status ='', Set_Dt  = null," &
                        "Set_Amt=0,Set_AmtPd=0,setlte_pd=0,Rebate_Mth=0,Comm_Pd=0,Admin_Pd=0,Repo_fee=0,storefee=0,Insurfee=0, Lte_Status = '', Rebate = 0 WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "'  ")
                End If
            Else
                ' Checking for O/S balance + O/S Late charges
                Dim LSbal_os As String
                LSbal_os = " ISNULL(cash_pr,0)-ISNULL(dpay,0)+ISNULL(interest,0)-ISNULL(tot_inspd,0)-(" & vRebate & ") +ISNULL(bal_lte,0)+" & vProfLoss & " "

                ' Update HP Master for Closed HP
                cls00Connection.UpdateDataZW("UPDATE HpMast01 SET KFFrom='ZS',KFTo='ZS',Ac_Status = '" & IIf(vReturnCheque = True, "O", vAc_Status) & "',Set_By='" & cls00Regional.String_Filter(vSet_by) & "', ProfLoss = " & vProfLoss &
                    ", Misc_Pd = " & vMisc_pd & ", Set_Type = '" & vSet_type & "', Set_Status = '" & vSet_type & "',Set_Amt=" & vSet_Amt & ",Set_AmtPd=" & vSet_AmtPd & ",setlte_pd=" & vSetlte_pd & ",Rebate_Mth=" & vRebate_Mth & ",Comm_Pd=" & vCommission & ",Admin_Pd=" & vAdminfee & ",Repo_fee=" & vRepo_fee & ",storefee=" & vStorefee & ",Insurfee=" & vInsurfee & ", " &
                    "Set_Dt = " & vSet_dt & ", Lte_Status = '" & vLte_status & "', Rebate = " & vRebate & IIf(vReturnCheque, "", ",ProcessFee=" & vProcessFee & ",ProcessFeePct=" & vProcessFeePct & " ") &
                    " WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' AND " & LSbal_os & " <= 0 ")

                ' Update HP Master for Open HP
                cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET KFFrom='ZS',KFTo='ZS',Ac_Status ='O',ProfLoss = 0, Misc_Pd = 0, Set_Type = '', Set_Status ='', Set_Dt  = null," &
                    "Set_Amt=0,Set_AmtPd=0,setlte_pd=0,Rebate_Mth=0,Comm_Pd=0,Admin_Pd=0,Repo_fee=0,storefee=0,Insurfee=0, " &
                    "Lte_Status = '', Rebate = 0 WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' AND " & LSbal_os & " > 0 ")
            End If
        End If

        If vAc_Status.Equals("O") Then
            cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET Ac_Status='O', Set_Dt=NULL WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "'")
        Else
            cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET Ac_Status='C', Set_Dt=" & vSet_dt & " WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "'")
        End If
    End Sub
    'finish
    Sub vhp01_HPMAST01_Clear_Sc4_dt(ByVal vHP_ac As String, ByVal vDsDstail As DataSet, ByVal I As Integer)
        Dim vBolGiroReturnCheque As Boolean = False

        If GetDsValue(vDsDstail, "Vouchernumber", I) <> "" Then
            Dim DsRecv As New DataSet
            DsRecv = cls00Connection.getDataSet("select paymenttype,cheque,appliedbase,CheqRtrnSourceID from m02recv where vouchernumber='" & cls00Regional.String_Filter(GetDsValue(vDsDstail, "Vouchernumber", I)) & "'")

            If cls05HP.IsReturnCheque(Val(GetDsValue(DsRecv, "appliedbase")), GetDsValue(DsRecv, "cheque")) Then
                vBolGiroReturnCheque = True
            End If

            DsRecv.Clear()
            DsRecv.Dispose()
        End If
        If vBolGiroReturnCheque Then
            cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET remind_dt=null, REMIND2R_DT=null, SC4_TM=null, REMINDER1_TM=null, REMINDER2_TM=null, SMSReminder1Date=null, SMSReminder2Date=null, SMS4ScDate=null, NotificationReminder1=null, NotificationReminder2=null, Notification4thSch=null, KFFrom='ZS',KFTo='ZS',remind_fee=" & (-1) * Val(GetDsValue(vDsDstail, "value1", I)) & ",sc4_fee=" & (-1) * Val(GetDsValue(vDsDstail, "value2", I)) & ",SC5_fee=" & (-1) * Val(GetDsValue(vDsDstail, "value3", I)) & ",FinalLet_FEE=" & (-1) * Val(GetDsValue(vDsDstail, "value5", I)) & ",WarningLet_fee=" & (-1) * Val(GetDsValue(vDsDstail, "value4", I)) & ",RepoSearchFee=" & (-1) * Val(GetDsValue(vDsDstail, "value6", I)) & "," &
                                                                   IIf(IsDate(GetDsValue(vDsDstail, "sc4_dt", I)), "sc4_dt=" & cls00Regional.String_SQLDate(GetDsValue(vDsDstail, "sc4_dt", I)) & ",", "") &
                                                                   IIf(IsDate(GetDsValue(vDsDstail, "SC4_EXPDT", I)), "SC4_EXPDT=" & cls00Regional.String_SQLDate(GetDsValue(vDsDstail, "SC4_EXPDT", I)) & ",", "") &
                                                                    IIf(IsDate(GetDsValue(vDsDstail, "repolet_dt", I)), "repolet_dt=" & cls00Regional.String_SQLDate(GetDsValue(vDsDstail, "repolet_dt", I)) & ",", "") &
                                                                    IIf(IsDate(GetDsValue(vDsDstail, "repo_dt", I)), "repo_dt=" & cls00Regional.String_SQLDate(GetDsValue(vDsDstail, "repo_dt", I)) & ",", "") &
                                                                    IIf(IsDate(GetDsValue(vDsDstail, "sc5_dt", I)), "sc5_dt=" & cls00Regional.String_SQLDate(GetDsValue(vDsDstail, "sc5_dt", I)) & ",", "") &
                                                                    IIf(IsDate(GetDsValue(vDsDstail, "SC5_EXPDT", I)), "SC5_EXPDT=" & cls00Regional.String_SQLDate(GetDsValue(vDsDstail, "SC5_EXPDT", I)) & ",", "") &
                                                                    "leg_dt=null,FinalLet_dt=null , OwnerValue= " & Val(GetDsValue(vDsDstail, "HPOwnerValue", I)) & " WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' ")
        Else
            cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET remind_dt=null, REMIND2R_DT=null, SC4_TM=null, REMINDER1_TM=null, REMINDER2_TM=null, SMSReminder1Date=null, SMSReminder2Date=null, SMS4ScDate=null, NotificationReminder1=null, NotificationReminder2=null, Notification4thSch=null, KFFrom='ZS',KFTo='ZS',sc4_fee=0,sc4_dt=null,SC4_EXPDT=NULL , sc5_fee=0, sc5_dt=null,SC5_EXPDT=NULL,STOREB_DT=NULL,STOREE_DT=NULL,repolet_dt=null,leg_dt=null, repo_dt=null,FinalLet_fee=0,WarningLet_fee=0,FinalLet_dt=null,rpol_no='',rpol_code='',OwnerValue=0,remind_fee=0 WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' ")   '[CHRISTIAN] 20130417 ST201304-000075
        End If

    End Sub

    Sub vhp01_HPMAST01_Clear_Sc4_dt_Reverse(ByVal vHP_ac As String, ByVal vDsDstail As DataSet, ByVal I As Integer)

        If GetDsValue(vDsDstail, "Vouchernumber", I) <> "" Then
            Dim DsRecv As New DataSet
            DsRecv = cls00Connection.getDataSet("select paymenttype,cheque,appliedbase,CheqRtrnSourceID from m02recv where vouchernumber='" & cls00Regional.String_Filter(GetDsValue(vDsDstail, "Vouchernumber", I)) & "'")

            cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET KFFrom='ZS',KFTo='ZS',remind_fee=" & (1) * Val(GetDsValue(vDsDstail, "value1", I)) & ",sc4_fee=" & (1) * Val(GetDsValue(vDsDstail, "value2", I)) & ",SC5_fee=" & (1) * Val(GetDsValue(vDsDstail, "value3", I)) & ",FinalLet_FEE=" & (1) * Val(GetDsValue(vDsDstail, "value5", I)) & ",WarningLet_fee=" & (1) * Val(GetDsValue(vDsDstail, "value4", I)) & ",RepoSearchFee=" & (1) * Val(GetDsValue(vDsDstail, "value6", I)) & "," &
                                                           IIf(IsDate(GetDsValue(vDsDstail, "sc4_dt", I)), "sc4_dt=" & cls00Regional.String_SQLDate(GetDsValue(vDsDstail, "sc4_dt", I)) & ",", "") &
                                                           IIf(IsDate(GetDsValue(vDsDstail, "SC4_EXPDT", I)), "SC4_EXPDT=" & cls00Regional.String_SQLDate(GetDsValue(vDsDstail, "SC4_EXPDT", I)) & ",", "") &
                                                            IIf(IsDate(GetDsValue(vDsDstail, "repolet_dt", I)), "repolet_dt=" & cls00Regional.String_SQLDate(GetDsValue(vDsDstail, "repolet_dt", I)) & ",", "") &
                                                            IIf(IsDate(GetDsValue(vDsDstail, "repo_dt", I)), "repo_dt=" & cls00Regional.String_SQLDate(GetDsValue(vDsDstail, "repo_dt", I)) & ",", "") &
                                                            IIf(IsDate(GetDsValue(vDsDstail, "sc5_dt", I)), "sc5_dt=" & cls00Regional.String_SQLDate(GetDsValue(vDsDstail, "sc5_dt", I)) & ",", "") &
                                                            IIf(IsDate(GetDsValue(vDsDstail, "SC5_EXPDT", I)), "SC5_EXPDT=" & cls00Regional.String_SQLDate(GetDsValue(vDsDstail, "SC5_EXPDT", I)) & ",", "") &
                                                            "leg_dt=null,FinalLet_dt=null , OwnerValue= " & Val(GetDsValue(vDsDstail, "HPOwnerValue", I)) & " WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "' ")

            DsRecv.Clear()
            DsRecv.Dispose()
        End If
    End Sub

    Public Function InsertHeader(ByVal vVoucherNumber As String,
                                                                                           ByVal vReceiptDate As Date,
                                                                                           ByVal vCalendarPeriod As String,
                                                                                           ByVal vGlPeriod As String,
                                                                                           ByVal vGlStatus As String,
                                                                                           ByVal vBankStatus As String,
                                                                                           ByVal vPaymentType As String,
                                                                                           ByVal vContactType As String,
                                                                                           ByVal vCustomerCode As String,
                                                                                           ByVal vReceiptFrom As String,
                                                                                           ByVal vContactTypeAcc As String,
                                                                                           ByVal vCustomerCodeAcc As String,
                                                                                           ByVal vReceiptFromAcc As String,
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

        Dim strSql As String = "UPDATE m02Recv set " &
                                    " VoucherNumber =@txtVoucherNumber, " &
                                    " ReceiptDate=@txtReceiptDate , " &
                                    " CalendarPeriod=@txtCalendarPeriod ," &
                                    " GlPeriod=@txtGlPeriod, " &
                                    " GlStatus=@txtGlStatus," &
                                    " BankStatus=@txtBankStatus, " &
                                    " PaymentType =@txtPaymentType, " &
                                    " ContactType=@txtContactType, " &
                                    " CustomerCode=@txtCustomerCode, " &
                                    " ReceiptFrom=@txtReceiptFrom, " &
                                    " ContactTypeAcc=@txtAccContactType, " &
                                    " CustomerCodeAcc=@txtAccId, " &
                                    " ReceiptFromAcc=@txtAccReceipt, " &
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

            Dim dsFieldLength As DataSet = pGetTableFields("m02Recv", vpConnStr)

            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            ' Add Command Parameters 
            cmdSql.Parameters.Add(New SqlParameter("@txtVoucherNumber", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtReceiptDate", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@txtCalendarPeriod", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtGlPeriod", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtGlStatus", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtBankStatus", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtPaymentType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtContactType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtCustomerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtReceiptFrom", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtAccContactType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtAccId", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtAccReceipt", SqlDbType.NVarChar))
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
            cmdSql.Parameters("@txtReceiptDate").Value = vReceiptDate
            cmdSql.Parameters("@txtCalendarPeriod").Value = Strings.Left(vCalendarPeriod, pGetFieldLength(dsFieldLength, "CalendarPeriod"))
            cmdSql.Parameters("@txtGlPeriod").Value = Strings.Left(vGlPeriod, pGetFieldLength(dsFieldLength, "GlPeriod"))
            cmdSql.Parameters("@txtGlStatus").Value = Strings.Left(vGlStatus, pGetFieldLength(dsFieldLength, "GlStatus"))
            cmdSql.Parameters("@txtBankStatus").Value = Strings.Left(vBankStatus, pGetFieldLength(dsFieldLength, "BankStatus"))
            cmdSql.Parameters("@txtPaymentType").Value = Strings.Left(vPaymentType, pGetFieldLength(dsFieldLength, "PaymentType"))
            cmdSql.Parameters("@txtContactType").Value = Strings.Left(vContactType, pGetFieldLength(dsFieldLength, "ContactType"))
            cmdSql.Parameters("@txtCustomerCode").Value = Strings.Left(vCustomerCode, pGetFieldLength(dsFieldLength, "CustomerCode"))
            cmdSql.Parameters("@txtReceiptFrom").Value = Strings.Left(vReceiptFrom, pGetFieldLength(dsFieldLength, "ReceiptFrom"))
            cmdSql.Parameters("@txtAccContactType").Value = Strings.Left(vContactTypeAcc, pGetFieldLength(dsFieldLength, "ContactTypeAcc"))
            cmdSql.Parameters("@txtAccId").Value = Strings.Left(vCustomerCodeAcc, pGetFieldLength(dsFieldLength, "CustomerCodeAcc"))
            cmdSql.Parameters("@txtAccReceipt").Value = Strings.Left(vReceiptFromAcc, pGetFieldLength(dsFieldLength, "ReceiptFromAcc"))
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
            MsgBox("<f02RecvEdit.InsertHeader> " & ex.Message)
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
                                                                             ByVal DBalanceOriginal As Double,
                                                                             ByVal DBalancebase As Double,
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
                                                                             ByVal vDDescription2 As String,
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
            Dim strSql As String = " UPDATE m02RecvDet SET " &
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
                                    " BalanceOriginal=@txtDBalanceOriginal , " &
                                    " Balancebase=@txtDBalancebase , " &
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
                                    " Description2  =@vDDescription2, " &
                                    " ContactType=@txtDContactType, " &
                                    " CustCode=@txtDCustCode " &
                                    " WHERE Code =@Code "

            ' Establish Connection
            conn.Open()

            Dim dsFieldLength As DataSet = pGetTableFields("m02RecvDet", vpConnStr)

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
            cmdSql.Parameters.Add(New SqlParameter("@txtDBalanceOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDBalancebase", SqlDbType.Decimal))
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
            cmdSql.Parameters.Add(New SqlParameter("@vDDescription2", SqlDbType.NVarChar))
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
            cmdSql.Parameters("@txtDBalanceOriginal").Value = CDbl(Val(DBalanceOriginal))
            cmdSql.Parameters("@txtDBalancebase").Value = CDbl(Val(DBalancebase))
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
            cmdSql.Parameters("@vDDescription2").Value = Strings.Left(cls00Regional.Nothing_toString(vDDescription2), pGetFieldLength(dsFieldLength, "Description2"))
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
            MsgBox("<z02Recv.InsertDetail> " & ex.Message)
        Finally
            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        End Try
    End Function

    'finish
    Public Function pRecvHeader_InsertRecords(ByVal vVoucherNumber As String,
                                                                                           ByVal vReceiptDate As Date,
                                                                                           ByVal vCalendarPeriod As String,
                                                                                           ByVal vGlPeriod As String,
                                                                                           ByVal vGlStatus As String,
                                                                                           ByVal vBankStatus As String,
                                                                                           ByVal vPaymentType As String,
                                                                                           ByVal vContactType As String,
                                                                                           ByVal vCustomerCode As String,
                                                                                           ByVal vReceiptFrom As String,
                                                                                           ByVal vContactTypeAcc As String,
                                                                                           ByVal vCustomerCodeAcc As String,
                                                                                           ByVal vReceiptFromAcc As String,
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
        pRecvHeader_InsertRecords = False

        Dim strSql As String = "UPDATE m02Recv set " &
                                    " VoucherNumber =@txtVoucherNumber, " &
                                    " ReceiptDate=@txtReceiptDate , " &
                                    " CalendarPeriod=@txtCalendarPeriod ," &
                                    " GlPeriod=@txtGlPeriod, " &
                                    " GlStatus=@txtGlStatus," &
                                    " BankStatus=@txtBankStatus, " &
                                    " PaymentType =@txtPaymentType, " &
                                    " ContactType=@txtContactType, " &
                                    " CustomerCode=@txtCustomerCode, " &
                                    " ReceiptFrom=@txtReceiptFrom, " &
                                    " ContactTypeAcc=@txtAccContactType, " &
                                    " CustomerCodeAcc=@txtAccId, " &
                                    " ReceiptFromAcc=@txtAccReceipt, " &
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

            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            ' Add Command Parameters 
            cmdSql.Parameters.Add(New SqlParameter("@txtVoucherNumber", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtReceiptDate", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@txtCalendarPeriod", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtGlPeriod", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtGlStatus", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtBankStatus", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtPaymentType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtContactType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtCustomerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtReceiptFrom", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtAccContactType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtAccId", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtAccReceipt", SqlDbType.NVarChar))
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
            If vVoucherNumber = "" Then
                vVoucherNumber = cls00DocControl.DocControl_Add("SYS", 6, cls00Regional.Period_SetNow())
            End If
            cmdSql.Parameters("@txtVoucherNumber").Value = vVoucherNumber
            cmdSql.Parameters("@txtReceiptDate").Value = vReceiptDate

            If vCalendarPeriod = "" Then
                If vppPeriodCurrent = "" Then
                    vCalendarPeriod = cls00Regional.Period_Calendar(vReceiptDate)
                Else
                    vCalendarPeriod = vppPeriodCurrent
                End If

            End If
            cmdSql.Parameters("@txtCalendarPeriod").Value = vCalendarPeriod

            If vGlPeriod = "" Then
                If vCalendarPeriod <> "" Then
                    vGlPeriod = cls00Regional.Period_Accounting(vCalendarPeriod)
                End If
            End If
            cmdSql.Parameters("@txtGlPeriod").Value = vGlPeriod
            cmdSql.Parameters("@txtGlStatus").Value = vGlStatus
            cmdSql.Parameters("@txtBankStatus").Value = vBankStatus
            If vPaymentType = "" Then
                If vppRecvF3DefPayType <> "" Then
                    vPaymentType = vppRecvF3DefPayType
                End If
            End If
            cmdSql.Parameters("@txtPaymentType").Value = vPaymentType
            cmdSql.Parameters("@txtContactType").Value = vContactType
            cmdSql.Parameters("@txtCustomerCode").Value = vCustomerCode
            cmdSql.Parameters("@txtReceiptFrom").Value = vReceiptFrom
            cmdSql.Parameters("@txtAccContactType").Value = vContactTypeAcc
            cmdSql.Parameters("@txtAccId").Value = vCustomerCodeAcc
            cmdSql.Parameters("@txtAccReceipt").Value = vReceiptFromAcc
            If vBankId = "" Then
                If vppRecvF3DefBank <> "" Then
                    vBankId = vppRecvF3DefBank
                End If
            End If
            If vBankId <> "" Then
                Dim vDsTemp = New DataSet
                vDsTemp = cls00Connection.getDataSet("SELECT BankId, Bank, Branch, AccountNumber, " &
                        "Currency, LedgerCode, SubLedgerCode, ChequePrefix " &
                        "FROM m02Bank WHERE 1 = 1 AND BankId = '" & cls00Regional.String_Filter(vppRecvF3DefBank) & "' ", vpConnStr)

                With vDsTemp
                    If .Tables(0).Rows.Count > 0 Then
                        vCheque = .Tables(0).Rows(0)!ChequePrefix.ToString
                        vLedgerCode = .Tables(0).Rows(0)!LedgerCode.ToString
                        vSubLedgerCode = .Tables(0).Rows(0)!SubLedgerCode.ToString
                    End If
                End With
                vDsTemp.Clear() : vDsTemp.Dispose()
            End If
            cmdSql.Parameters("@txtCheque").Value = vCheque
            cmdSql.Parameters("@txtChequeDate").Value = vChequeDate
            cmdSql.Parameters("@txtChqCurrency").Value = vChequeCurrency
            cmdSql.Parameters("@txtChequeAmount").Value = vChequeAmount

            cmdSql.Parameters("@txtBankId").Value = vBankId
            cmdSql.Parameters("@txtBankExchangeRate").Value = vBankExchangeRate
            cmdSql.Parameters("@txtBankAmount").Value = vBankAmount
            cmdSql.Parameters("@txtBaseExchangeRate").Value = vExchangeRate
            cmdSql.Parameters("@txtBaseAmount").Value = vBaseAmount
            cmdSql.Parameters("@txtAppliedBase").Value = vAppliedBase
            cmdSql.Parameters("@vAppliedOriginal").Value = vAppliedOriginal
            cmdSql.Parameters("@vLedgerCode").Value = vLedgerCode
            cmdSql.Parameters("@vSubLedgerCode").Value = vSubLedgerCode
            cmdSql.Parameters("@vLedgername").Value = vLedgername
            cmdSql.Parameters("@txtComments").Value = vComments
            cmdSql.Parameters("@txtStaffId").Value = vstaffid
            cmdSql.Parameters("@txtEntryDate").Value = vEntryDate
            cmdSql.Parameters("@txtLastAddEditStaff").Value = vLastAddEditStaff
            cmdSql.Parameters("@txtLastAddEdit").Value = vLastAddEdit
            cmdSql.Parameters("@txtAddr1").Value = vAddr1
            cmdSql.Parameters("@txtAddr2").Value = vAddr2
            cmdSql.Parameters("@txtAddr3").Value = vAddr3
            cmdSql.Parameters("@txtAddr4").Value = vAddr4
            cmdSql.Parameters("@txtBankBranch").Value = vBranch
            cmdSql.Parameters("@txtBankDate").Value = vBankDate
            cmdSql.Parameters("@txtLocation").Value = vLocation
            cmdSql.Parameters("@txtPostStatus").Value = vPostStatus
            cmdSql.Parameters("@code").Value = vcode

            ' Execute Query
            cmdSql.ExecuteNonQuery()
            pRecvHeader_InsertRecords = True

            ' Close Connection 
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        Catch ex As Exception
            MsgBox("<f02RecvEdit.pAddRecord> " & ex.Message)
        End Try
    End Function
    'finish - 1st Detail Inserted Function
    Public Function pRecvDetails_InsertRecords(ByVal DVoucherNumber As String,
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
                                                                             ByVal DBalanceOriginal As Double,
                                                                             ByVal DBalancebase As Double,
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
                                                                             ByVal vDDescription2 As String,
                                                                             ByVal DContactType As String,
                                                                             ByVal DCustCode As String,
                                                                             ByVal vSTAFFID As String,
                                                                             ByVal vEntryDate As Date,
                                                                             ByVal vLastAddEdit As Date,
                                                                             ByVal vLastAddEditStaff As String,
                                                                             ByVal DCode As Double) As Boolean

        pRecvDetails_InsertRecords = False

        If DVoucherNumber = "" Then Exit Function

        Dim conn As New SqlConnection(vpConnStr)

        Try
            Dim strSql As String = " UPDATE m02RecvDet SET " &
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
                                    " BalanceOriginal=@txtDBalanceOriginal , " &
                                    " Balancebase=@txtDBalancebase , " &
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
                                    " Description2  =@vDDescription2, " &
                                    " ContactType=@txtDContactType, " &
                                    " CustCode=@txtDCustCode " &
                                    " WHERE Code =@Code "

            ' Establish Connection
            conn.Open()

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
            cmdSql.Parameters.Add(New SqlParameter("@txtDBalanceOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDBalancebase", SqlDbType.Decimal))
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
            cmdSql.Parameters.Add(New SqlParameter("@vDDescription2", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDContactType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDCustCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vSTAFFID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vEntryDate", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@vLastAddEdit", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@vLastAddEditStaff", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal))

            ' Set Parameter 

            cmdSql.Parameters("@txtDVoucherNumber").Value = DVoucherNumber
            cmdSql.Parameters("@txtDSubCode").Value = DSubCode
            If vppZclinicPostRecRef <> "" Then
                Dim Ds As New DataSet
                Ds = cls00Connection.getDataSet("Select * from m02RefMonitor where RefType='" & vppZclinicPostRecRef & "'")
                DLedgerCode = GetDsValue(Ds, "LedgerCode")
                DGst = GetDsValue(Ds, "Gst")
                DGstRate = GetDsValue(Ds, "GstRate")
                DSubLedgerCode = GetDsValue(Ds, "SubLedgerCode")
            End If
            DQuantity = 1
            cmdSql.Parameters("@txtDRefType").Value = DRefType
            cmdSql.Parameters("@txtDCOSTCODE").Value = DCOSTCODE
            cmdSql.Parameters("@txtDItemCode").Value = DItemCode
            cmdSql.Parameters("@txtDLedgerCode").Value = DLedgerCode
            cmdSql.Parameters("@txtDSubLedgerCode").Value = DSubLedgerCode
            cmdSql.Parameters("@txtDLedgerName").Value = DLedgerName
            cmdSql.Parameters("@txtDDepartment").Value = DDepartment
            cmdSql.Parameters("@txtDProspectID").Value = DProspectID
            cmdSql.Parameters("@txtDJobOrder").Value = DJobOrder
            cmdSql.Parameters("@txtDGrpDetName").Value = DGrpDetName
            cmdSql.Parameters("@vDGroupId").Value = cls00Regional.Nothing_toString(vDGroupId)
            cmdSql.Parameters("@vDDetailID").Value = cls00Regional.Nothing_toString(vDDetailID)
            cmdSql.Parameters("@vDMainRefCode").Value = cls00Regional.Nothing_toString(vDMainRefCode)
            If vppGstRegNos = "" Then DGst = "NA"
            cmdSql.Parameters("@txtDGst").Value = DGst
            cmdSql.Parameters("@txtDGstRate").Value = DGstRate
            cmdSql.Parameters("@txtDQuantity").Value = DQuantity
            cmdSql.Parameters("@txtDUnitMs").Value = DUnitMs
            cmdSql.Parameters("@txtDExchangeRate").Value = CDbl(Val(DExchangeRate))
            cmdSql.Parameters("@txtDTaxBase").Value = CDbl(Val(DTaxBase))
            cmdSql.Parameters("@txtDOriginalCurrency").Value = DOriginalCurrency
            cmdSql.Parameters("@txtDExchangePL").Value = CDbl(Val(DExchangePL))
            cmdSql.Parameters("@txtDUnitOriginal").Value = CDbl(Val(DUnitOriginal))
            cmdSql.Parameters("@txtDUnitBase").Value = CDbl(Val(DUnitBase))
            cmdSql.Parameters("@txtDGstOriginal").Value = CDbl(Val(DGstOriginal))
            cmdSql.Parameters("@txtDGstBase").Value = CDbl(Val(DGstBase))
            cmdSql.Parameters("@txtDValueOriginal").Value = CDbl(Val(DValueOriginal))
            cmdSql.Parameters("@txtDValueBase").Value = CDbl(Val(DValueBase))
            cmdSql.Parameters("@txtDAppliedOriginal").Value = CDbl(Val(DAppliedOriginal))
            cmdSql.Parameters("@txtDAppliedBase").Value = CDbl(Val(DAppliedBase))
            cmdSql.Parameters("@txtDBalanceOriginal").Value = CDbl(Val(DBalanceOriginal))
            cmdSql.Parameters("@txtDBalancebase").Value = CDbl(Val(DBalancebase))
            cmdSql.Parameters("@txtDDescription").Value = DDescription
            cmdSql.Parameters("@vDSubTaxCode").Value = cls00Regional.Nothing_toString(vDSubTaxCode)
            cmdSql.Parameters("@vDSubUnitOriginal").Value = CDbl(Val(cls00Regional.Nothing_toString(vDsubUnitOriginal)))
            cmdSql.Parameters("@vDsubValueOriginal").Value = CDbl(Val(cls00Regional.Nothing_toString(vDsubValueOriginal)))
            cmdSql.Parameters("@vDSubGSTOriginal").Value = CDbl(Val(cls00Regional.Nothing_toString(vDSubGSTOriginal)))
            cmdSql.Parameters("@vDSubUnitBase").Value = CDbl(Val(cls00Regional.Nothing_toString(vDSubUnitBase)))
            cmdSql.Parameters("@vDsubValueBase").Value = CDbl(Val(cls00Regional.Nothing_toString(vDsubValueBase)))
            cmdSql.Parameters("@vDsubGSTBase").Value = CDbl(Val(cls00Regional.Nothing_toString(vDsubGSTBase)))
            cmdSql.Parameters("@vDSubGstRate").Value = CDbl(Val(cls00Regional.Nothing_toString(vDSubGstRate)))
            cmdSql.Parameters("@vDsubTaxBase").Value = CDbl(Val(cls00Regional.Nothing_toString(vDsubTaxBase)))
            cmdSql.Parameters("@vDSubType").Value = cls00Regional.Nothing_toString(vDSubType)
            cmdSql.Parameters("@vDDescription2").Value = cls00Regional.Nothing_toString(vDDescription2)
            cmdSql.Parameters("@txtDContactType").Value = DContactType
            cmdSql.Parameters("@txtDCustCode").Value = DCustCode
            cmdSql.Parameters("@vSTAFFID").Value = cls00Regional.Nothing_toString(vpStaffId)
            cmdSql.Parameters("@vEntryDate").Value = vEntryDate
            cmdSql.Parameters("@vLastAddEdit").Value = vLastAddEdit
            cmdSql.Parameters("@vLastAddEditstaff").Value = vLastAddEditStaff
            cmdSql.Parameters("@Code").Value = DCode

            ' Execute Query
            cmdSql.ExecuteNonQuery()
            pRecvDetails_InsertRecords = True
        Catch ex As Exception
            MsgBox("<z02Recv.pRecvDetails_InsertRecords> " & ex.Message)
        Finally
            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        End Try
    End Function
    'finish - The Rest Details Inserted Function
    Public Function pRecvRetDetails_InsertRecords(ByVal DVoucherNumber As String,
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
                                                                                      ByVal DBalanceOriginal As Double,
                                                                                      ByVal DBalancebase As Double,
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
                                                                                      ByVal vDDescription2 As String,
                                                                                      ByVal txtDContactType As String,
                                                                                      ByVal txtDCustCode As String,
                                                                                      ByVal vSTAFFID As String,
                                                                                      ByVal vEntryDate As Date,
                                                                                      ByVal vLastAddEdit As Date,
                                                                                      ByVal vLastAddEditStaff As String,
                                                                                      ByVal DCode As Double) As Boolean

        pRecvRetDetails_InsertRecords = False
        If DVoucherNumber = "" Then Exit Function
        Dim conn As New SqlConnection(vpConnStr)

        Try
            Dim strSql As String = " UPDATE m02RecvDet SET " &
                                    " VoucherNumber =@txtDVoucherNumber, " &
                                    " SubCode=@txtDSubCode," &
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
                                    " BalanceOriginal=@txtDBalanceOriginal , " &
                                    " Balancebase=@txtDBalancebase , " &
                                    " Description =@txtDDescription, " &
                                    " SubTaxCode =@vDSubTaxCode  ," &
                                    " subUnitOriginal =@vDsubUnitOriginal  ," &
                                    " subValueOriginal =@vDsubValueOriginal  ," &
                                    " SubGSTOriginal  =@vDSubGSTOriginal   ," &
                                    " SubUnitBase  =@vDSubUnitBase   ," &
                                    " subValueBase  =@vDsubValueBase   ," &
                                    " subGSTBase  =@vDsubGSTBase   ," &
                                    " SubGstRate  =@vDSubGstRate   ," &
                                    " subTaxBase  =@vDsubTaxBase ," &
                                    " SubType  =@vDSubType ," &
                                    " STAFFID  =@vSTAFFID ," &
                                    " EntryDate  =@vEntryDate ," &
                                    " LastAddEdit  =@vLastAddEdit," &
                                    " LastAddEditStaff  =@vLastAddEditStaff ," &
                                    " Description2  =@vDDescription2, " &
                                    " ContactType=@txtDContactType, " &
                                    " CustCode=@txtDCustCode " &
                                    " WHERE Code =@Code "

            ' Establish Connection
            conn.Open()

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
            cmdSql.Parameters.Add(New SqlParameter("@txtDBalanceOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDBalancebase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDDescription", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vDSubTaxCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubUnitOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubValueOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDSubGSTOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDSubUnitBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubValueBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubGSTBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDSubGstRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubTaxBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDSubType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vDDescription2", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDContactType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDCustCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vSTAFFID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vEntryDate", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@vLastAddEdit", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@vLastAddEditStaff", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal))


            ' Set Parameter 

            Dim dsRecv As New DataSet
            dsRecv = cls00Connection.getDataSet("Select * from m02Recv where VoucherNumber='" & DVoucherNumber & "'")
            If DOriginalCurrency = "" Then
                DOriginalCurrency = dsRecv.Tables(0).Rows(0)!ChequeCurrency.ToString
            End If
            If Val(DExchangeRate) = 0 Then
                DExchangeRate = dsRecv.Tables(0).Rows(0)!ExchangeRate.ToString()
            End If
            If vppGstRegNos = "" Then DGst = "NA"
            cmdSql.Parameters("@txtDVoucherNumber").Value = DVoucherNumber
            cmdSql.Parameters("@txtDSubCode").Value = DSubCode
            cmdSql.Parameters("@txtDRefType").Value = DRefType
            cmdSql.Parameters("@txtDCOSTCODE").Value = DCOSTCODE
            cmdSql.Parameters("@txtDItemCode").Value = DItemCode
            cmdSql.Parameters("@txtDLedgerCode").Value = DLedgerCode
            cmdSql.Parameters("@txtDSubLedgerCode").Value = DSubLedgerCode
            cmdSql.Parameters("@txtDLedgerName").Value = DLedgerName
            cmdSql.Parameters("@txtDDepartment").Value = DDepartment
            cmdSql.Parameters("@txtDProspectID").Value = DProspectID
            cmdSql.Parameters("@txtDJobOrder").Value = DJobOrder
            cmdSql.Parameters("@txtDGrpDetName").Value = DGrpDetName
            cmdSql.Parameters("@vDGroupId").Value = cls00Regional.Nothing_toString(vDGroupId)
            cmdSql.Parameters("@vDDetailID").Value = cls00Regional.Nothing_toString(vDDetailID)
            cmdSql.Parameters("@vDMainRefCode").Value = cls00Regional.Nothing_toString(vDMainRefCode)

            cmdSql.Parameters("@txtDGst").Value = DGst
            cmdSql.Parameters("@txtDGstRate").Value = CDbl(Val(DGstRate))
            cmdSql.Parameters("@txtDQuantity").Value = CDbl(Val(DQuantity))
            cmdSql.Parameters("@txtDUnitMs").Value = DUnitMs

            cmdSql.Parameters("@txtDExchangeRate").Value = CDbl(Val(DExchangeRate))
            cmdSql.Parameters("@txtDTaxBase").Value = CDbl(Val(DTaxBase))

            cmdSql.Parameters("@txtDOriginalCurrency").Value = DOriginalCurrency
            cmdSql.Parameters("@txtDExchangePL").Value = CDbl(Val(DExchangePL))
            cmdSql.Parameters("@txtDUnitOriginal").Value = CDbl(Val(DUnitOriginal))
            cmdSql.Parameters("@txtDUnitBase").Value = CDbl(Val(DUnitBase))
            cmdSql.Parameters("@txtDGstOriginal").Value = CDbl(Val(DGstOriginal))
            cmdSql.Parameters("@txtDGstBase").Value = CDbl(Val(DGstBase))
            cmdSql.Parameters("@txtDValueOriginal").Value = CDbl(Val(DValueOriginal))
            cmdSql.Parameters("@txtDValueBase").Value = CDbl(Val(DValueBase))
            cmdSql.Parameters("@txtDAppliedOriginal").Value = CDbl(Val(DAppliedOriginal))
            cmdSql.Parameters("@txtDAppliedBase").Value = CDbl(Val(DAppliedBase))
            cmdSql.Parameters("@txtDBalanceOriginal").Value = CDbl(Val(DBalanceOriginal))
            cmdSql.Parameters("@txtDBalancebase").Value = CDbl(Val(DBalancebase))
            If DDescription = "" Then
                DDescription = dsRecv.Tables(0).Rows(0)!Comments.ToString
            End If
            cmdSql.Parameters("@txtDDescription").Value = DDescription
            cmdSql.Parameters("@vDSubTaxCode").Value = cls00Regional.Nothing_toString(vDSubTaxCode)
            cmdSql.Parameters("@vDSubUnitOriginal").Value = CDbl(Val(cls00Regional.Nothing_toString(vDsubUnitOriginal)))
            cmdSql.Parameters("@vDsubValueOriginal").Value = CDbl(Val(cls00Regional.Nothing_toString(vDsubValueOriginal)))
            cmdSql.Parameters("@vDSubGSTOriginal").Value = CDbl(Val(cls00Regional.Nothing_toString(vDSubGSTOriginal)))
            cmdSql.Parameters("@vDSubUnitBase").Value = CDbl(Val(cls00Regional.Nothing_toString(vDSubUnitBase)))
            cmdSql.Parameters("@vDsubValueBase").Value = CDbl(Val(cls00Regional.Nothing_toString(vDsubValueBase)))
            cmdSql.Parameters("@vDsubGSTBase").Value = CDbl(Val(cls00Regional.Nothing_toString(vDsubGSTBase)))
            cmdSql.Parameters("@vDSubGstRate").Value = CDbl(Val(cls00Regional.Nothing_toString(vDSubGstRate)))
            cmdSql.Parameters("@vDsubTaxBase").Value = CDbl(Val(cls00Regional.Nothing_toString(vDsubTaxBase)))
            cmdSql.Parameters("@vDSubType").Value = cls00Regional.Nothing_toString(vDSubType)
            cmdSql.Parameters("@vDDescription2").Value = cls00Regional.Nothing_toString(vDDescription2)
            cmdSql.Parameters("@txtDContactType").Value = txtDContactType
            cmdSql.Parameters("@txtDCustCode").Value = txtDCustCode
            cmdSql.Parameters("@vSTAFFID").Value = cls00Regional.Nothing_toString(vSTAFFID)
            cmdSql.Parameters("@vEntryDate").Value = vEntryDate
            cmdSql.Parameters("@vLastAddEdit").Value = vLastAddEdit
            cmdSql.Parameters("@vLastAddEditstaff").Value = cls00Regional.Nothing_toString(vLastAddEditStaff)
            cmdSql.Parameters("@Code").Value = DCode

            dsRecv.Clear()
            dsRecv.Dispose()
            ' Execute Query
            cmdSql.ExecuteNonQuery()
            pRecvRetDetails_InsertRecords = True
        Catch ex As Exception
            MsgBox("<f02RecvEditDet.pSqlAddDetRecord> " & ex.Message)
        Finally
            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        End Try
    End Function

    Public Sub UpdateHeaderValues(ByVal pVoucherNumber As String)
        Try
            Dim dsH As New DataSet
            dsH = cls00Connection.getDataSet("select BankStatus from m02recv where vouchernumber='" & cls00Regional.String_Filter(pVoucherNumber) & "'")
            If GetDsValue(dsH, "BankStatus") <> "O" Then Exit Sub

            Dim NeedUpdate As Boolean = True
            Dim vRsTemp As New DataSet
            vRsTemp = cls00Connection.getDataSet("SELECT VoucherNumber FROM m02RecvDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' AND  (SubCode='HPHI' OR SubCode='HPHS') ")
            If RowCount(vRsTemp) <= 0 Then
                NeedUpdate = False
            Else
                vRsTemp.Clear()
                vRsTemp = cls00Connection.getDataSet("SELECT VoucherNumber FROM m02RecvDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' AND  not (SubCode='HPHI' OR SubCode='HPHS') ")
                If RowCount(vRsTemp) > 0 Then
                    NeedUpdate = False
                End If
            End If

            vRsTemp.Clear() : vRsTemp.Dispose()
            If NeedUpdate Then
                cls00Connection.UpdateData("UPDATE m02Recv SET ChequeAmount=AppliedBase WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' and isnull(ChequeAmount,0)=0 ")
                cls00Connection.UpdateData("UPDATE m02Recv SET BankAmount=AppliedBase WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' and isnull(BankAmount,0)=0 ")
                cls00Connection.UpdateData("UPDATE m02Recv SET BaseAmount=AppliedBase WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' and isnull(BaseAmount,0)=0 ")
            End If

            dsH.Clear()
            dsH.Dispose()
        Catch ex As Exception
            MsgBox("<z02Recv.UpdateHeaderValues> " & ex.Message)
        End Try
    End Sub
    'finish 
    Public Function pHPHIHPHS_CheckTrans(ByVal vVoucherNumber As String, Optional ByVal PROMPT As Boolean = False, Optional ByVal vAction As String = "REVERSE") As Boolean  '[CHENGWENKAI]ST201306-131 1109 25062013
        pHPHIHPHS_CheckTrans = True
        Dim dsHPHI_HPHSDist As New DataSet
        dsHPHI_HPHSDist = pRecDistHPHI_HPHS(vVoucherNumber)
        If dsHPHI_HPHSDist.Tables(0).Rows.Count > 0 Then
            With dsHPHI_HPHSDist
                Dim i As Integer
                For i = 0 To .Tables(0).Rows.Count - 1
                    If .Tables(0).Rows(i)!SubCode = "HPHI" Or .Tables(0).Rows(i)!SubCode = "HPHS" Then
                        Dim LShp_ac As String, LSvoucherNumber As String = ""
                        LShp_ac = m02RecvDist_RefType(vVoucherNumber)    'get HP Ac.no
                        LSvoucherNumber = cls05HP.HPTRAN01_JournalNo(LShp_ac)
                        If LSvoucherNumber.Trim <> "" And LSvoucherNumber <> vVoucherNumber Then
                            If PROMPT Then
                                Call MsgBox("You CANNOT " & vAction & " this Receipt Voucher " & Chr(13) & Chr(13) & " This is not the last transaction for HP : " & LShp_ac &
                                  Chr(13) & Chr(13) & "The last Receipt Voucher is >> " & LSvoucherNumber, vbCritical)
                            End If
                            pHPHIHPHS_CheckTrans = False
                            Exit Function
                        End If
                        If cls05HP.VHP01_HPMAST01_LockCollectionStatusCheck(.Tables(0).Rows(i)!reftype) = True Then
                            If PROMPT Then
                                Call MsgBox("You CANNOT " & vAction & " this Receipt Voucher " & Chr(13) & Chr(13) & " This HP : " & LShp_ac & " is Lock Collection !", vbCritical)
                            End If
                            pHPHIHPHS_CheckTrans = False
                            Exit Function
                        End If
                    End If
                Next i
            End With
            dsHPHI_HPHSDist.Clear()
            dsHPHI_HPHSDist.Dispose()
        End If
    End Function
    'finish 
    Private Function pRecDistHPHI_HPHS(ByVal vVouchernumber As String) As DataSet '[CHENGWENKAI]ST201306-131 1109 25062013
        pRecDistHPHI_HPHS = Nothing
        Try
            Dim vDsStrDIST As String, vDs02RecvDist As DataSet
            vDsStrDIST = "SELECT * FROM m02RecvDet WHERE VoucherNumber = '" & vVouchernumber & "' AND (SubCode ='HPHI' OR SubCode='HPHS')"
            vDs02RecvDist = cls00Connection.getDataSet(vDsStrDIST, vpConnStr)
            Return vDs02RecvDist
        Catch ex As Exception
            MsgBox("<f02Recv.pRecDistHPHI_HPHS> " & ex.Message)
        End Try
    End Function

    Public Sub Recal_AddChgs(ByVal hp_Ac As String)
        If hp_Ac = "" Then Exit Sub
        Dim RsRecalAdd As New DataSet
        Dim RecalAddSQL As String
        Dim ARRLIST(14) As String, Datefield(14) As String
        ARRLIST(0) = "DPDP"
        ARRLIST(1) = "REPO"
        ARRLIST(2) = "STOR"
        ARRLIST(3) = "TRAN"
        ARRLIST(4) = "DISB"
        ARRLIST(5) = "REPR"
        ARRLIST(6) = "LEGA"
        ARRLIST(7) = "MIIN"
        ARRLIST(8) = "MISC"
        ARRLIST(9) = "CDSV"
        ARRLIST(10) = "KNFE"
        ARRLIST(11) = "OTH1"
        ARRLIST(12) = "OTH2"
        ARRLIST(13) = "OTH3"

        Datefield(0) = "DOWNDEP"
        Datefield(1) = "repo_fee"
        Datefield(2) = "storefee"
        Datefield(3) = "TRANSFEE"
        Datefield(4) = "DISBFEE"
        Datefield(5) = "REPAIRFEE"
        Datefield(6) = "LEGALFEE"
        Datefield(7) = "insurfee"
        Datefield(8) = "MISCFEE"
        Datefield(9) = "CARDFEE"
        Datefield(10) = "KNOCKFEE"
        Datefield(11) = "OTH1FEE"
        Datefield(12) = "OTH2FEE"
        Datefield(13) = "OTH3FEE"


        For i = 0 To 13
            RsRecalAdd = New DataSet
            RecalAddSQL = "SELECT SUM(Amount) AS summ_Amount FROM ZWAddCharges where Module='HPHI' and KeyRefNo ='" & cls00Regional.String_Filter(hp_Ac) & "' AND ACostType='" & cls00Regional.String_Filter(ARRLIST(i)) & "' AND (STATUS ='P' OR STATUS IS NULL OR STATUS =''  ) AND ISNULL(TRANSTYPE,'')<>'SUPP' "
            RsRecalAdd = cls00Connection.getDataSetZW(RecalAddSQL)
            If RowCount(RsRecalAdd) > 0 Then
                cls00Connection.UpdateDataZW(" Update hpmast01 set " & Datefield(i) & " = " & Val(GetDsValue(RsRecalAdd, "summ_Amount")) & ",KFFrom='ZS',KFTo='ZS' where hp_ac ='" & cls00Regional.String_Filter(hp_Ac) & "'")
            End If
            RsRecalAdd.Clear() : RsRecalAdd.Dispose()
        Next i

    End Sub

    Public Sub BDAV_UPDATE(ByVal vAction As String, ByVal BLOCK_NO As String, ByVal REG_NO As String, ByVal LEDGER_CODE As String, ByVal SUB_LEDGER_CODE As String, ByVal LEDGER_NAME As String, ByVal GST_TYPE As String, ByVal CURRENCY As String, ByVal UNIT_ORIGINAL As Decimal, ByVal DESCRIPTION As String, ByVal DET_CODE As String, ByVal QTY As Decimal)
        Try
            BDAV_UPDATE(vAction, BLOCK_NO, REG_NO, LEDGER_CODE, SUB_LEDGER_CODE, LEDGER_NAME, GST_TYPE, CURRENCY, UNIT_ORIGINAL, DESCRIPTION, DET_CODE, True, QTY)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub BDAV_UPDATE(ByVal vAction As String, ByVal BLOCK_NO As String, ByVal REG_NO As String, ByVal LEDGER_CODE As String, ByVal SUB_LEDGER_CODE As String,
                           ByVal LEDGER_NAME As String, ByVal GST_TYPE As String, ByVal CURRENCY As String, ByVal UNIT_ORIGINAL As Decimal, ByVal DESCRIPTION As String, ByVal DET_CODE As String, ByVal pPrompt As Boolean, ByVal QTY As Decimal)

        Using dsRecvDet As DataSet = cls00Connection.getDataSet("SELECT * FROM m02RecvDet WHERE CODE=" & DET_CODE)
            If RowCount(dsRecvDet) > 0 Then

                Dim voucherNumber As String = ""
                Dim docuKey As New z00DocuKey
                docuKey.DocuType = "RECV"
                docuKey.DocuID = GetDsValue(dsRecvDet, "VoucherNumber")

                Using dsPayv As DataSet = cls00Connection.getDataSet("SELECT Code, VoucherNumber FROM m02Payv WHERE DocuType='RECV' AND DocuSubType='BDAV' AND DocuID='" & cls00Regional.String_Filter(GetDsValue(dsRecvDet, "VoucherNumber")) & "' AND DocuSubID='" & cls00Regional.String_Filter(BLOCK_NO) & "'")
                    If RowCount(dsPayv) > 0 Then
                        voucherNumber = GetDsValue(dsPayv, "VoucherNumber")
                        Call Global.z02Payv.m02payv.M02PAYV_REVERSE(Val(GetDsValue(dsPayv, "Code")), False, False, docuKey)
                        cls00Connection.UpdateData("UPDATE m02Payv SET PostStatus='V' WHERE Code=" & Val(GetDsValue(dsPayv, "Code")))
                    End If
                End Using

                If vAction = "U" Then
                    Dim BankID As String = ""
                    Dim PaymentType As String = ""
                    Dim ChequeRef As String = ""
                    Dim Finance As String = ""
                    Dim FirstDueDate As Date = Now
                    Dim Period As String = ""
                    Dim strSql As String

                    vpSearchItem1 = BLOCK_NO
                    vpSearchItem2 = REG_NO

                    vpError = False
                    Dim f02BDAVUpdate As New f02BDAVUpdate
                    f02BDAVUpdate.ShowDialog()
                    If vpError = False Then
                        BankID = vpSearchItem3
                        PaymentType = vpSearchItem4
                        ChequeRef = vpSearchItem5

                        Dim vDsHPBlock As DataSet = cls00Connection.getDataSetZW("select * from hpblok01 where blockno='" & cls00Regional.String_Filter(BLOCK_NO) & "' ")
                        If RowCount(vDsHPBlock) <= 0 Then Exit Sub
                        Finance = GetDsValue(vDsHPBlock, "Finance")
                        FirstDueDate = CDate(GetDsValue(vDsHPBlock, "Due_1st"))
                        Period = cls00Regional.Period_Calendar(FirstDueDate)

                        Dim vDsContactMaster As DataSet = cls00Connection.getDataSet("SELECT A.* FROM m03ContactMaster A inner join " & vpSqlDatabaseZW88 & ".dbo.HPBANK88 B on A.ContID=B.ContID where B.Code='" & cls00Regional.String_Filter(Finance) & "'")
                        If RowCount(vDsContactMaster) <= 0 Then
                            vDsContactMaster = cls00Connection.getDataSet("SELECT A.* FROM m03ContactMaster A inner join " & vpSqlDatabaseZW88 & ".dbo.HPBANK88 B on A.ContID=B.Code where B.Code='" & cls00Regional.String_Filter(Finance) & "'")
                            If RowCount(vDsContactMaster) <= 0 Then Exit Sub
                        End If

                        Dim intSqlCode As Integer = 0
                        If voucherNumber = "" Then
                            intSqlCode = cls02Payv.InitSqlCode("m02Payv", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
                            If intSqlCode = 0 Then Exit Sub
                            voucherNumber = cls00DocControl.DocControl_Add(cls02bank.Bank_Prefix("PAYV", BankID), vppDocWidthPayv, Period)
                        Else
                            cls00Connection.UpdateData("DELETE FROM m02PayvDet WHERE VoucherNumber='" & cls00Regional.String_Filter(voucherNumber) & "'")
                            intSqlCode = cls00Common.pGetSqlCode("m02Payv", "VoucherNumber", voucherNumber, vpConnStr)
                        End If

                        strSql = "UPDATE m02Payv SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', " &
                                    " VoucherNumber ='" & voucherNumber & "', " &
                                    " SubmitStatus ='O', " &
                                    " ApprovalStatus ='O', " &
                                    " IssueStatus ='O', " &
                                    " FS ='O', " &
                                    " CalendarPeriod='" & Period & "' ," &
                                    " PaymentType ='" & PaymentType & "', " &
                                    " PaymentDate=CONVERT(SMALLDATETIME,'" & FirstDueDate.Date & "',103 ) , " &
                                    " BankId='" & BankID & "' , " &
                                    " Cheque='" & ChequeRef & "' , " &
                                    " ChequeDate=CONVERT(SMALLDATETIME,'" & FirstDueDate.Date & "',103 ), " &
                                    " GlPeriod='" & cls00Regional.Period_Accounting(Period) & "', " &
                                    " ChequeCurrency='" & CURRENCY & "', " &
                                    " ChequeAmount=0, " &
                                    " ExchangeRate=1, " &
                                    " BankExchangeRate=1, " &
                                    " BaseAmount=0, " &
                                    " BankAmount=0, " &
                                    " AppliedBase=0, " &
                                    " ContactTypeAcc='" & GetDsValue(vDsContactMaster, "ContType") & "', " &
                                    " CustomerCodeAcc='" & GetDsValue(vDsContactMaster, "CONTID") & "', " &
                                    " PaymentToAcc='" & GetDsValue(vDsContactMaster, "CONTNAME") & "', " &
                                    " ContactType='" & GetDsValue(vDsContactMaster, "ContType") & "', " &
                                    " CustomerCode='" & GetDsValue(vDsContactMaster, "CONTID") & "', " &
                                    " PaymentTo='" & GetDsValue(vDsContactMaster, "CONTNAME") & "', " &
                                    " Comments='" & DESCRIPTION & "', " &
                                    " Addr1='" & GetDsValue(vDsContactMaster, "ContBILLAddress1") & "', " &
                                    " Addr2='" & GetDsValue(vDsContactMaster, "ContBILLStreet") & "', " &
                                    " Addr3='" & GetDsValue(vDsContactMaster, "ContBILLBuilding") & "', " &
                                    " Addr4='" & GetDsValue(vDsContactMaster, "ContBILLCountry") & "', " &
                                    " PostStatus='O', " &
                                    " GlStatus='O'," &
                                    " BankStatus='O', " &
                                    " StaffId='" & vpStaffId & "', " &
                                    " DocuType='RECV', " &
                                    " DocuSubType='BDAV', " &
                                    " DocuCode='" & DET_CODE & "', " &
                                    " DocuID='" & cls00Regional.String_Filter(GetDsValue(dsRecvDet, "VoucherNumber")) & "', " &
                                    " DocuSubID='" & cls00Regional.String_Filter(BLOCK_NO) & "', " &
                                    " EntryDate=GETDATE() , " &
                                    " LastAddEditStaff='" & vpStaffId & "', " &
                                    " LastAddEdit=GETDATE(), " &
                                    " LedgerCode='" & LEDGER_CODE & "', " &
                                    " CFStatus='O' " &
                                    " WHERE CODE =" & intSqlCode

                        cls00Connection.UpdateData(strSql)

                        Call pHPFI_Import(BankID, voucherNumber, BLOCK_NO, REG_NO, Period, Math.Abs(QTY))

                        Dim intDetSqlCode = cls02Payv.InitSqlCode("m02PayvDet", "RefType", "StaffId", vpStaffId, vpConnStr)
                        If intDetSqlCode = 0 Then
                            Throw New Exception("Error When Initializing New Record! Please Check Connection")
                            Exit Sub
                        End If

                        strSql = " UPDATE m02PayvDet SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', " &
                                " VoucherNumber ='" & voucherNumber & "', " &
                                " SubCode='BDAV', " &
                                " MainRefCode ='" & DET_CODE & "'  ," &
                                " RefType ='" & BLOCK_NO & "', " &
                                " Description ='" & DESCRIPTION & "', " &
                                " LedgerCode='" & LEDGER_CODE & "' , " &
                                " SubLedgerCode='" & SUB_LEDGER_CODE & "' , " &
                                " LedgerName='" & LEDGER_NAME & "' , " &
                                " CostCode ='" & REG_NO & "'  ," &
                                " Quantity=" & QTY & " , " &
                                " Currency='" & CURRENCY & "' , " &
                                " ExchangeRate=1 , " &
                                " UnitOriginal=" & Math.Abs(UNIT_ORIGINAL * QTY) & " , " &
                                " UnitBase=" & Math.Abs(UNIT_ORIGINAL * QTY) & " , " &
                                " ValueOriginal=" & UNIT_ORIGINAL * QTY & " , " &
                                " ValueBase =" & UNIT_ORIGINAL * QTY & ", " &
                                " AppliedOriginal =" & UNIT_ORIGINAL * QTY & ", " &
                                " AppliedBase=" & UNIT_ORIGINAL * QTY & " , " &
                                " TaxBase =" & UNIT_ORIGINAL * QTY & ", " &
                                " Gst='" & GST_TYPE & "' , " &
                                " GstRate=0 , " &
                                " GstOriginal=0 , " &
                                " GstBase=0 , " &
                                " ContactType='" & GetDsValue(vDsContactMaster, "ContType") & "',  " &
                                " CustCode='" & GetDsValue(vDsContactMaster, "CONTID") & "',  " &
                                " CustName='" & GetDsValue(vDsContactMaster, "CONTNAME") & "',  " &
                                " StaffId='" & vpStaffId & "', " &
                                " EntryDate=GETDATE(), " &
                                " LastAddEditStaff='" & vpStaffId & "', " &
                                " LastAddEdit=GETDATE() " &
                                " WHERE Code =" & intDetSqlCode

                        cls00Connection.UpdateData(strSql)
                        cls02GL.UpdateHeader(voucherNumber, "PAYV")

                        Global.z02Payv.m02payv.M02PAYV_UPDATE(intSqlCode.ToString, False, docuKey)

                        vDsContactMaster.Clear()
                        vDsContactMaster.Dispose()

                        vDsHPBlock.Clear()
                        vDsHPBlock.Dispose()
                    End If

                    f02BDAVUpdate.Close()
                    f02BDAVUpdate.Dispose()
                End If
            End If
        End Using

    End Sub

    Private Function pHPFI_Import(ByVal BankID As String, ByVal VoucherNumber As String, ByVal BlockNo As String, ByVal CostCode As String, ByVal Period As String, pQty As Decimal) As Boolean
        pHPFI_Import = False

        Dim tmpSysShowLoading As String = vppSysShowLoading
        vppSysShowLoading = "N"

        Try
            If cls00Regional.Period_RVLOCKE(Period) = "Y" Then
                MsgBox("This Calendar Period is LOCKED!", vbCritical)
                Exit Function
            End If
            If Trim(BankID) = "" Then
                Call MsgBox("Bank ID is BLANK!", vbCritical)
                Exit Function
            End If
            If cls02bank.Bank_Exist(Trim(BankID)) = False Then
                Call MsgBox("Bank ID does not exist!", vbCritical)
                Exit Function
            End If

            Dim intSqlCode As Integer = cls02Payv.InitSqlCode("m02PayvDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            Dim f05BDInstEdit As f05BDInstEdit = New f05BDInstEdit
            f05BDInstEdit.LblImportWating.Visible = True
            f05BDInstEdit.LblImportWating.BringToFront()
            f05BDInstEdit.LblImportWating.Left = 265
            f05BDInstEdit.LblImportWating.Top = 229
            f05BDInstEdit.LblImportWating.Refresh()
            f05BDInstEdit.RecvNoInst = pQty

            f05BDInstEdit.setEventAction("ADD")
            f05BDInstEdit.setvEventReferenceComeFrom("PAYV")
            f05BDInstEdit.txtVoucherNumber.Text = VoucherNumber
            f05BDInstEdit.Show() : f05BDInstEdit.Refresh()
            f05BDInstEdit.txtRefType.Text = BlockNo
            f05BDInstEdit.txtCostCode.Text = CostCode
            f05BDInstEdit.Refresh()
            Dim dsv As New DataSet
            dsv = cls00Connection.getDataSetZW("SELECT * FROM hpbveh01 WHERE blockno = '" & cls00Regional.String_Filter(BlockNo) & "'")
            If RowCount(dsv) <= 0 Then
                If MsgBox("No vehicle(s) under this block : " & BlockNo & " !" & Chr(13) & "So can not do instalment data entry!" & Chr(13) & "Continue Next Record ?", vbYesNo + vbExclamation) = vbYes Then
                    GoTo NextR
                Else
                    Exit Function
                End If
            End If
            dsv.Clear() : dsv.Dispose()
            Call f05BDInstEdit.txtRefType_LostFocus(New Object, New EventArgs) : f05BDInstEdit.Refresh()
            Call f05BDInstEdit.mskPaymentDate_LostFocus(New Object, New EventArgs) : f05BDInstEdit.Refresh()
            If Format2Value(f05BDInstEdit.txtInsnumb.Text) = 0 Then f05BDInstEdit.txtInsnumb.Text = 1 : f05BDInstEdit.Refresh()
            Dim MIinsnumb As Double = Format2Value(f05BDInstEdit.txtInsnumb.Text)
            If MIinsnumb > Format2Value(f05BDInstEdit.txtNo_ins.Text) - Format2Value(f05BDInstEdit.txtno_inspd.Text) Then ' more than left
                If MsgBox("Number of instalment only left : " & Str(Format2Value(f05BDInstEdit.txtNo_ins.Text) - Format2Value(f05BDInstEdit.txtno_inspd.Text)) & Chr(13) & "Continue Next Record ?", vbYesNo + vbExclamation, "Invalid Range") = vbYes Then
                    GoTo NextR
                Else
                    Exit Function
                End If
            ElseIf MIinsnumb < 0 Then
                If MsgBox("Number of instalment can not be minus." & Chr(13) & "Continue Next Record ?", vbYesNo + vbExclamation, "Invalid Range") = vbYes Then
                    GoTo NextR
                Else
                    Exit Function
                End If
            End If
            Call f05BDInstEdit.txtInsnumb_LostFocus(New Object, New EventArgs) : f05BDInstEdit.Refresh()
            Call f05BDInstEdit.txtInstamt_LostFocus(New Object, New EventArgs) : f05BDInstEdit.Refresh()
            Call f05BDInstEdit.txtLte_pd_LostFocus(New Object, New EventArgs) : f05BDInstEdit.Refresh()
            Call f05BDInstEdit.btnSave_Click(New Object, New EventArgs) : f05BDInstEdit.Refresh()
            Call f05BDInstEdit.btnExit_Click(New Object, New EventArgs) : f05BDInstEdit.Refresh()
NextR:
            intSqlCode = Val(f05BDInstEdit.getEventCode)
            f05BDInstEdit.LblImportWating.Visible = False : f05BDInstEdit.LblImportWating.Refresh()
            f05BDInstEdit.Close() : f05BDInstEdit.Dispose()


        Catch ex As Exception
            Throw ex
        Finally
            vppSysShowLoading = tmpSysShowLoading
        End Try
        pHPFI_Import = True
    End Function

    Private Sub pAddChargesRecord(ByVal DsFee_TRAN As DataSet, ByVal pDsDetail As DataSet, ByVal I As Integer)
        Dim Amount As Decimal
        Dim insertStr As String
        Dim receiptDate As String = ""
        If IsDate(cls00Common.pGetFiledValue("m02Recv", "ReceiptDate", "VoucherNumber", GetDsValue(pDsDetail, "VoucherNumber", I), vpConnStr)) Then
            receiptDate = "CONVERT(DATETIME, '" & CDate(cls00Common.pGetFiledValue("m02Recv", "ReceiptDate", "VoucherNumber", GetDsValue(pDsDetail, "VoucherNumber", I), vpConnStr)).ToString("dd/MM/yyyy") & "', 103) "
        Else
            receiptDate = "NULL"
        End If
        Amount = Format2Value(GetDsValue(DsFee_TRAN, "DPDP"))
        If Amount <> 0 Then
            Amount = -Format2Value(Amount)
            insertStr = " INSERT INTO [ZWAddCharges] ([Module], [KeyRefNo], [Reg_no], [Rev], [TransDate], [TransRef],[TransType], [ACostType], [Amount], [Description], [ENTRY_DT], [ENTRY_Staff], [Source],[SourceModule],[STATUS]) " &
                         " VALUES ('HPHI','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "CostCode", I)) & "','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "revno", I)) & "', " & receiptDate & ",'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "VoucherNumber", I)) & "','RECV','" & cls00Regional.String_Filter("DPDP") & "'," & Format2Value(Amount) & ",'SYSTEM GENERATE',CONVERT(DATETIME,'" & Now() & "',103),'" & cls00Regional.String_Filter(vpStaffId) & "','','','O')"
            cls00Connection.UpdateDataZW(insertStr)
        End If

        Amount = Format2Value(GetDsValue(DsFee_TRAN, "REPO"))
        If Amount <> 0 Then
            Amount = -Format2Value(Amount)
            insertStr = " INSERT INTO [ZWAddCharges] ([Module], [KeyRefNo], [Reg_no], [Rev], [TransDate], [TransRef],[TransType], [ACostType], [Amount], [Description], [ENTRY_DT], [ENTRY_Staff], [Source],[SourceModule],[STATUS]) " &
                         " VALUES ('HPHI','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "CostCode", I)) & "','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "revno", I)) & "', " & receiptDate & ",'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "VoucherNumber", I)) & "','RECV','" & cls00Regional.String_Filter("REPO") & "'," & Format2Value(Amount) & ",'SYSTEM GENERATE',CONVERT(DATETIME,'" & Now() & "',103),'" & cls00Regional.String_Filter(vpStaffId) & "','','','O')"
            cls00Connection.UpdateDataZW(insertStr)
        End If

        Amount = Format2Value(GetDsValue(DsFee_TRAN, "STOR"))
        If Amount <> 0 Then
            'Amount = IIf(Format2Value(Amount) < 0, Format2Value(Amount), -Format2Value(Amount))
            Amount = -Format2Value(Amount)
            insertStr = " INSERT INTO [ZWAddCharges] ([Module], [KeyRefNo], [Reg_no], [Rev], [TransDate], [TransRef],[TransType], [ACostType], [Amount], [Description], [ENTRY_DT], [ENTRY_Staff], [Source],[SourceModule],[STATUS]) " &
                         " VALUES ('HPHI','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "CostCode", I)) & "','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "revno", I)) & "', " & receiptDate & ",'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "VoucherNumber", I)) & "','RECV','" & cls00Regional.String_Filter("STOR") & "'," & Format2Value(Amount) & ",'SYSTEM GENERATE',CONVERT(DATETIME,'" & Now() & "',103),'" & cls00Regional.String_Filter(vpStaffId) & "','','','O')"
            cls00Connection.UpdateDataZW(insertStr)
        End If

        Amount = Format2Value(GetDsValue(DsFee_TRAN, "TRAN"))
        If Amount <> 0 Then
            Amount = -Format2Value(Amount)
            insertStr = " INSERT INTO [ZWAddCharges] ([Module], [KeyRefNo], [Reg_no], [Rev], [TransDate], [TransRef],[TransType], [ACostType], [Amount], [Description], [ENTRY_DT], [ENTRY_Staff], [Source],[SourceModule],[STATUS]) " &
                         " VALUES ('HPHI','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "CostCode", I)) & "','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "revno", I)) & "', " & receiptDate & ",'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "VoucherNumber", I)) & "','RECV','" & cls00Regional.String_Filter("TRAN") & "'," & Format2Value(Amount) & ",'SYSTEM GENERATE',CONVERT(DATETIME,'" & Now() & "',103),'" & cls00Regional.String_Filter(vpStaffId) & "','','','O')"
            cls00Connection.UpdateDataZW(insertStr)
        End If

        Amount = Format2Value(GetDsValue(DsFee_TRAN, "DISB"))
        If Amount <> 0 Then
            Amount = -Format2Value(Amount)
            insertStr = " INSERT INTO [ZWAddCharges] ([Module], [KeyRefNo], [Reg_no], [Rev], [TransDate], [TransRef],[TransType], [ACostType], [Amount], [Description], [ENTRY_DT], [ENTRY_Staff], [Source],[SourceModule],[STATUS]) " &
                         " VALUES ('HPHI','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "CostCode", I)) & "','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "revno", I)) & "', " & receiptDate & ",'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "VoucherNumber", I)) & "','RECV','" & cls00Regional.String_Filter("DISB") & "'," & Format2Value(Amount) & ",'SYSTEM GENERATE',CONVERT(DATETIME,'" & Now() & "',103),'" & cls00Regional.String_Filter(vpStaffId) & "','','','O')"
            cls00Connection.UpdateDataZW(insertStr)
        End If

        Amount = Format2Value(GetDsValue(DsFee_TRAN, "REPR"))
        If Amount <> 0 Then
            Amount = -Format2Value(Amount)
            insertStr = " INSERT INTO [ZWAddCharges] ([Module], [KeyRefNo], [Reg_no], [Rev], [TransDate], [TransRef],[TransType], [ACostType], [Amount], [Description], [ENTRY_DT], [ENTRY_Staff], [Source],[SourceModule],[STATUS]) " &
                         " VALUES ('HPHI','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "CostCode", I)) & "','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "revno", I)) & "', " & receiptDate & ",'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "VoucherNumber", I)) & "','RECV','" & cls00Regional.String_Filter("REPR") & "'," & Format2Value(Amount) & ",'SYSTEM GENERATE',CONVERT(DATETIME,'" & Now() & "',103),'" & cls00Regional.String_Filter(vpStaffId) & "','','','O')"
            cls00Connection.UpdateDataZW(insertStr)
        End If

        Amount = Format2Value(GetDsValue(DsFee_TRAN, "LEGA"))
        If Amount <> 0 Then
            Amount = -Format2Value(Amount)
            insertStr = " INSERT INTO [ZWAddCharges] ([Module], [KeyRefNo], [Reg_no], [Rev], [TransDate], [TransRef],[TransType], [ACostType], [Amount], [Description], [ENTRY_DT], [ENTRY_Staff], [Source],[SourceModule],[STATUS]) " &
                         " VALUES ('HPHI','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "CostCode", I)) & "','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "revno", I)) & "', " & receiptDate & ",'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "VoucherNumber", I)) & "','RECV','" & cls00Regional.String_Filter("LEGA") & "'," & Format2Value(Amount) & ",'SYSTEM GENERATE',CONVERT(DATETIME,'" & Now() & "',103),'" & cls00Regional.String_Filter(vpStaffId) & "','','','O')"
            cls00Connection.UpdateDataZW(insertStr)
        End If

        Amount = Format2Value(GetDsValue(DsFee_TRAN, "MIIN"))
        If Amount <> 0 Then
            Amount = -Format2Value(Amount)
            insertStr = " INSERT INTO [ZWAddCharges] ([Module], [KeyRefNo], [Reg_no], [Rev], [TransDate], [TransRef],[TransType], [ACostType], [Amount], [Description], [ENTRY_DT], [ENTRY_Staff], [Source],[SourceModule],[STATUS]) " &
                         " VALUES ('HPHI','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "CostCode", I)) & "','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "revno", I)) & "', " & receiptDate & ",'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "VoucherNumber", I)) & "','RECV','" & cls00Regional.String_Filter("MIIN") & "'," & Format2Value(Amount) & ",'SYSTEM GENERATE',CONVERT(DATETIME,'" & Now() & "',103),'" & cls00Regional.String_Filter(vpStaffId) & "','','','O')"
            cls00Connection.UpdateDataZW(insertStr)
        End If

        Amount = Format2Value(GetDsValue(DsFee_TRAN, "MISC"))
        If Amount <> 0 Then
            Amount = -Format2Value(Amount)
            insertStr = " INSERT INTO [ZWAddCharges] ([Module], [KeyRefNo], [Reg_no], [Rev], [TransDate], [TransRef],[TransType], [ACostType], [Amount], [Description], [ENTRY_DT], [ENTRY_Staff], [Source],[SourceModule],[STATUS]) " &
                         " VALUES ('HPHI','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "CostCode", I)) & "','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "revno", I)) & "', " & receiptDate & ",'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "VoucherNumber", I)) & "','RECV','" & cls00Regional.String_Filter("MISC") & "'," & Format2Value(Amount) & ",'SYSTEM GENERATE',CONVERT(DATETIME,'" & Now() & "',103),'" & cls00Regional.String_Filter(vpStaffId) & "','','','O')"
            cls00Connection.UpdateDataZW(insertStr)
        End If

        Amount = Format2Value(GetDsValue(DsFee_TRAN, "CDSV"))
        If Amount <> 0 Then
            Amount = -Format2Value(Amount)
            insertStr = " INSERT INTO [ZWAddCharges] ([Module], [KeyRefNo], [Reg_no], [Rev], [TransDate], [TransRef],[TransType], [ACostType], [Amount], [Description], [ENTRY_DT], [ENTRY_Staff], [Source],[SourceModule],[STATUS]) " &
                         " VALUES ('HPHI','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "CostCode", I)) & "','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "revno", I)) & "', " & receiptDate & ",'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "VoucherNumber", I)) & "','RECV','" & cls00Regional.String_Filter("CDSV") & "'," & Format2Value(Amount) & ",'SYSTEM GENERATE',CONVERT(DATETIME,'" & Now() & "',103),'" & cls00Regional.String_Filter(vpStaffId) & "','','','O')"
            cls00Connection.UpdateDataZW(insertStr)
        End If

        Amount = Format2Value(GetDsValue(DsFee_TRAN, "KNFE"))
        If Amount <> 0 Then
            Amount = -Format2Value(Amount)
            insertStr = " INSERT INTO [ZWAddCharges] ([Module], [KeyRefNo], [Reg_no], [Rev], [TransDate], [TransRef],[TransType], [ACostType], [Amount], [Description], [ENTRY_DT], [ENTRY_Staff], [Source],[SourceModule],[STATUS]) " &
                         " VALUES ('HPHI','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "CostCode", I)) & "','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "revno", I)) & "', " & receiptDate & ",'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "VoucherNumber", I)) & "','RECV','" & cls00Regional.String_Filter("KNFE") & "'," & Format2Value(Amount) & ",'SYSTEM GENERATE',CONVERT(DATETIME,'" & Now() & "',103),'" & cls00Regional.String_Filter(vpStaffId) & "','','','O')"
            cls00Connection.UpdateDataZW(insertStr)
        End If

        Amount = Format2Value(GetDsValue(DsFee_TRAN, "OTH1"))
        If Amount <> 0 Then
            Amount = -Format2Value(Amount)
            insertStr = " INSERT INTO [ZWAddCharges] ([Module], [KeyRefNo], [Reg_no], [Rev], [TransDate], [TransRef],[TransType], [ACostType], [Amount], [Description], [ENTRY_DT], [ENTRY_Staff], [Source],[SourceModule],[STATUS]) " &
                         " VALUES ('HPHI','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "CostCode", I)) & "','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "revno", I)) & "', " & receiptDate & ",'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "VoucherNumber", I)) & "','RECV','" & cls00Regional.String_Filter("OTH1") & "'," & Format2Value(Amount) & ",'SYSTEM GENERATE',CONVERT(DATETIME,'" & Now() & "',103),'" & cls00Regional.String_Filter(vpStaffId) & "','','','O')"
            cls00Connection.UpdateDataZW(insertStr)
        End If

        Amount = Format2Value(GetDsValue(DsFee_TRAN, "OTH2"))
        If Amount <> 0 Then
            Amount = -Format2Value(Amount)
            insertStr = " INSERT INTO [ZWAddCharges] ([Module], [KeyRefNo], [Reg_no], [Rev], [TransDate], [TransRef],[TransType], [ACostType], [Amount], [Description], [ENTRY_DT], [ENTRY_Staff], [Source],[SourceModule],[STATUS]) " &
                         " VALUES ('HPHI','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "CostCode", I)) & "','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "revno", I)) & "', " & receiptDate & ",'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "VoucherNumber", I)) & "','RECV','" & cls00Regional.String_Filter("OTH2") & "'," & Format2Value(Amount) & ",'SYSTEM GENERATE',CONVERT(DATETIME,'" & Now() & "',103),'" & cls00Regional.String_Filter(vpStaffId) & "','','','O')"
            cls00Connection.UpdateDataZW(insertStr)
        End If

        Amount = Format2Value(GetDsValue(DsFee_TRAN, "OTH3"))
        If Amount <> 0 Then
            Amount = -Format2Value(Amount)
            insertStr = " INSERT INTO [ZWAddCharges] ([Module], [KeyRefNo], [Reg_no], [Rev], [TransDate], [TransRef],[TransType], [ACostType], [Amount], [Description], [ENTRY_DT], [ENTRY_Staff], [Source],[SourceModule],[STATUS]) " &
                         " VALUES ('HPHI','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "CostCode", I)) & "','" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "revno", I)) & "', " & receiptDate & ",'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "VoucherNumber", I)) & "','RECV','" & cls00Regional.String_Filter("OTH3") & "'," & Format2Value(Amount) & ",'SYSTEM GENERATE',CONVERT(DATETIME,'" & Now() & "',103),'" & cls00Regional.String_Filter(vpStaffId) & "','','','O')"
            cls00Connection.UpdateDataZW(insertStr)
        End If
    End Sub

    Private Sub PVOU_UPDATE(ByVal pAction As String, ByVal pVoucherNo As String, ByVal pIssueTo As String, ByVal pReceiptNo As String, ByVal pReceiptDate As String, ByVal pValueBase As Decimal)
        If pAction = "U" Then
            If cls18POS.m18Voucher_isExists(pVoucherNo) Then
                Dim Datestr As String = ""
                Dim strBranch As String = ""
                strBranch = cls00Common.pGetFiledValue("m02recv", "Branch", "VoucherNumber", pReceiptNo, vpConnStr)
                If IsDate(pReceiptDate) Then
                    Datestr = " convert(datetime,'" & pReceiptDate & "',103) "
                Else
                    Datestr = " Null "
                End If
                cls00Connection.UpdateData("update m18Voucher Set st='I', BranchIssued='" & strBranch & "',IssueTo='" & cls00Regional.String_Filter(pIssueTo) & "', DateIssue=" & Datestr & ", IssueBy='" & cls00Regional.String_Filter(vpStaffId) & "',WebFlowFrom='ZS',WebFlowTo='ZS',WebEditSource='ZS',WebLastEditDevice=N'" & Strings.Left(cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)), 25) & "' where VoucherNumber='" & cls00Regional.String_Filter(pVoucherNo) & "' ")
                Call pInsertVoucherTrans(pVoucherNo, pValueBase, pReceiptNo)
                Call pInsertMemberActivity(pVoucherNo, pReceiptNo, pValueBase)
            End If
        ElseIf pAction = "R" Then
            If cls18POS.m18Voucher_isExists(pVoucherNo) Then

                cls00Connection.UpdateData("update m18Voucher Set st='O', IssueTo='', BranchIssued='', DateIssue=null,WebFlowFrom='ZS',WebFlowTo='ZS',WebEditSource='ZS',WebLastEditDevice=N'" & Strings.Left(cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)), 25) & "'  where VoucherNumber='" & cls00Regional.String_Filter(pVoucherNo) & "' ")
                If vpMod1303 Then
                    Dim dsTrans As New DataSet
                    dsTrans = cls00Connection.getDataSet("select code from m18VoucherTrans where RefDocNo=N'" & cls00Regional.String_Filter(pReceiptNo) & "' And ModuleX='RECV' And VoucherNumber=N'" & cls00Regional.String_Filter(pVoucherNo) & "'")
                    If RowCount(dsTrans) > 0 Then
                        Dim strCode As String = ""
                        For i = 0 To RowCount(dsTrans) - 1
                            If strCode.Trim <> "" Then strCode = strCode & ","
                            strCode = strCode & Val(GetDsValue(dsTrans, "code", i))
                        Next
                        cls00Connection.setConnStrMysql()
                        Call cls00Connection.mySqlUpdate("delete from  w18VoucherTrans where code in (" & strCode & ") ", vpConnStrMySQL)
                    End If
                    dsTrans.Dispose()
                End If

                cls00Connection.UpdateData("delete from m18VoucherTrans where VoucherNumber=N'" & cls00Regional.String_Filter(pVoucherNo) & "' and ModuleX='RECV' and RefDocNo=N'" & cls00Regional.String_Filter(pReceiptNo) & "'")
            End If
        End If
    End Sub

    Public Sub pInsertVoucherTrans(ByVal pVoucherNo As String, ByVal pValueBase As Decimal, ByVal pReceiptNo As String)
        Dim dsVoucher As DataSet = cls00Connection.getDataSet("select * from m18Voucher where VoucherNumber='" & cls00Regional.String_Filter(pVoucherNo) & "'")
        Dim strBranch As String = ""
        strBranch = cls00Common.pGetFiledValue("m02recv", "Branch", "VoucherNumber", pReceiptNo, vpConnStr)
        If RowCount(dsVoucher) > 0 Then
            Dim initSqlCode As Decimal = cls00Common.InitSqlCode("m18VoucherTrans", "VoucherNumber", "EntryStaff", vpStaffId, vpConnStr)
            If DBSetNull2Zero("m18VoucherTrans", "Code", initSqlCode) = False Then Throw New Exception("SET NUMBERIC ERROR !")

            Dim strSql As String = "UPDATE m18VoucherTrans SET " &
                                        "VoucherNumber =@txtVoucherNumber, " &
                                        "TranType =@txtTranType, " &
                                        "TranDate =@mskTranDate, " &
                                        "TranTo =@txtTranTo, " &
                                        "Debit =@txtDebit, " &
                                        "Credit =@txtCredit, " &
                                        "ModuleX ='RECV', " &
                                        "BranchIssued=@txtBranchIssued," &
                                        "RefDocNo =@txtRefDocNo, " &
                                        "WebCreateDeviceID =@txtWebCreateDeviceID, " &
                                        "WebCreateSource =@txtWebCreateSource, " &
                                        " WebFlowFrom = @txtWebFlowFrom, " &
                                        " WebFlowTo = @txtWebFlowTo, " &
                                        " WebEditSource = @txtWebEditSource, " &
                                        " WebLastEditDevice = @txtWebLastEditDevice, " &
                                        "EntryStaff = @txtEntryStaff, " &
                                        "EntryDate = @txtEntryDate, " &
                                        "LastAddEditStaff = @txtLastAddEditStaff, " &
                                        "LastAddEditDate = @txtLastAddEditDate " &
                                        "WHERE Code = @Code "

            Try
                ' Establish Connection 
                Dim conn As New SqlConnection(vpConnStr)
                conn.Open()

                ' Create Command
                Dim cmdSql As SqlCommand = conn.CreateCommand()
                cmdSql.CommandText = strSql

                Dim dsFieldLength As New DataSet
                dsFieldLength = pGetTableFields("m18VoucherTrans", vpConnStr)

                ' Add Command Parameters 
                cmdSql.Parameters.Add(New SqlParameter("@txtRefDocNo", SqlDbType.NVarChar)).Value = Strings.Left(pReceiptNo, pGetFieldLength(dsFieldLength, "RefDocNo"))
                cmdSql.Parameters.Add(New SqlParameter("@txtVoucherNumber", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(dsVoucher, "VoucherNumber"), pGetFieldLength(dsFieldLength, "VoucherNumber"))
                cmdSql.Parameters.Add(New SqlParameter("@txtTranType", SqlDbType.NVarChar)).Value = Strings.Left("ISSUE OUT", pGetFieldLength(dsFieldLength, "TranType"))

                If IsDate(GetDsValue(dsVoucher, "DateIssue")) Then
                    cmdSql.Parameters.Add(New SqlParameter("@mskTranDate", SqlDbType.DateTime)).Value = CDate(GetDsValue(dsVoucher, "DateIssue"))
                Else
                    cmdSql.Parameters.Add(New SqlParameter("@mskTranDate", SqlDbType.DateTime)).Value = DBNull.Value
                End If

                cmdSql.Parameters.Add(New SqlParameter("@txtBranchIssued", SqlDbType.NVarChar)).Value = Strings.Left(strBranch, 100)
                cmdSql.Parameters.Add(New SqlParameter("@txtTranTo", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(dsVoucher, "IssueTo"), pGetFieldLength(dsFieldLength, "TranTo"))
                cmdSql.Parameters.Add(New SqlParameter("@txtDebit", SqlDbType.Decimal)).Value = Val(pValueBase)
                cmdSql.Parameters.Add(New SqlParameter("@txtCredit", SqlDbType.Decimal)).Value = 0
                cmdSql.Parameters.Add(New SqlParameter("@txtWebCreateDeviceID", SqlDbType.NVarChar)).Value = Strings.Left(SystemInformation.ComputerName, 25)
                cmdSql.Parameters.Add(New SqlParameter("@txtWebCreateSource", SqlDbType.NVarChar)).Value = "ZS"
                cmdSql.Parameters.Add(New SqlParameter("@txtWebFlowFrom", SqlDbType.NVarChar)).Value = "ZS"
                cmdSql.Parameters.Add(New SqlParameter("@txtWebFlowTo", SqlDbType.NVarChar)).Value = "ZS"
                cmdSql.Parameters.Add(New SqlParameter("@txtWebEditSource", SqlDbType.NVarChar)).Value = "ZS"
                cmdSql.Parameters.Add(New SqlParameter("@txtWebLastEditDevice", SqlDbType.NVarChar)).Value = Strings.Left(SystemInformation.ComputerName, 25)
                cmdSql.Parameters.Add(New SqlParameter("@txtEntryStaff", SqlDbType.NVarChar)).Value = Strings.Left(vpStaffId, pGetFieldLength(dsFieldLength, "EntryStaff"))
                cmdSql.Parameters.Add(New SqlParameter("@txtEntryDate", SqlDbType.DateTime)).Value = Now
                cmdSql.Parameters.Add(New SqlParameter("@txtLastAddEditStaff", SqlDbType.NVarChar)).Value = Strings.Left(vpStaffId, pGetFieldLength(dsFieldLength, "EntryStaff"))
                cmdSql.Parameters.Add(New SqlParameter("@txtLastAddEditDate", SqlDbType.DateTime)).Value = Now
                cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal)).Value = initSqlCode

                ' Execute Query
                cmdSql.ExecuteNonQuery()
                Call cls00Common.pProcessNullFields("m18VoucherTrans", vpConnStr, "code=" & initSqlCode)

                ' Close Connection
                If (conn.State = ConnectionState.Open) Then
                    conn.Close()
                End If
            Catch ex As Exception
                Throw ex
            End Try
        End If
    End Sub

    Private Sub pInsertMemberActivity(ByVal pVoucherNo As String, ByVal pReceiptNo As String, ByVal pValueBase As Decimal)
        Dim dsVoucher As DataSet = cls00Connection.getDataSet("select * from m18Voucher where VoucherNumber='" & cls00Regional.String_Filter(pVoucherNo) & "'")
        If RowCount(dsVoucher) > 0 Then
            Dim initSqlCode As Decimal = cls00Common.InitSqlCode("m18MemberActivity", "ClientName", "StaffID", vpStaffId, vpConnStr)
            If DBSetNull2Zero("m18MemberActivity", "Code", initSqlCode) = False Then Throw New Exception("SET NUMBERIC ERROR !")

            Dim strSql As String = "UPDATE m18MemberActivity SET " &
                                        "Type =@txtType, " &
                                        "ClientID =@txtClientID, " &
                                        "ClientName =@txtClientName, " &
                                        "DateActivity =@mskDateActivity, " &
                                        "TimeActivity =@mskTimeActivity, " &
                                        "Purpose =@txtPurpose, " &
                                        "Reference =@txtReference, " &
                                        "ModuleX =@txtModuleX, " &
                                        "Comments =@txtComments, " &
                                        "Staff = @txtStaff, " &
                                        "StaffID = @txtStaffID " &
                                        "WHERE Code = @Code "

            Try
                ' Establish Connection 
                Dim conn As New SqlConnection(vpConnStr)
                conn.Open()

                ' Create Command
                Dim cmdSql As SqlCommand = conn.CreateCommand()
                cmdSql.CommandText = strSql

                Dim dsFieldLength As New DataSet
                dsFieldLength = pGetTableFields("m18MemberActivity", vpConnStr)

                ' Add Command Parameters 
                cmdSql.Parameters.Add(New SqlParameter("@txtType", SqlDbType.NVarChar)).Value = Strings.Left("MEMBER", pGetFieldLength(dsFieldLength, "Type"))
                cmdSql.Parameters.Add(New SqlParameter("@txtClientID", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(dsVoucher, "IssueTo"), pGetFieldLength(dsFieldLength, "ClientID"))
                cmdSql.Parameters.Add(New SqlParameter("@txtClientName", SqlDbType.NVarChar)).Value = Strings.Left(cls18POS.m18Member_Name(GetDsValue(dsVoucher, "IssueTo")), pGetFieldLength(dsFieldLength, "ClientName"))

                cmdSql.Parameters.Add(New SqlParameter("@mskDateActivity", SqlDbType.DateTime)).Value = Now
                cmdSql.Parameters.Add(New SqlParameter("@mskTimeActivity", SqlDbType.NVarChar)).Value = Now.ToString("HH:mm:ss")
                cmdSql.Parameters.Add(New SqlParameter("@txtPurpose", SqlDbType.NVarChar)).Value = Strings.Left("PUR-VOUCHER", pGetFieldLength(dsFieldLength, "Purpose"))
                cmdSql.Parameters.Add(New SqlParameter("@txtReference", SqlDbType.NVarChar)).Value = Strings.Left(pReceiptNo, pGetFieldLength(dsFieldLength, "Reference"))
                cmdSql.Parameters.Add(New SqlParameter("@txtModuleX", SqlDbType.NVarChar)).Value = Strings.Left("RECV", pGetFieldLength(dsFieldLength, "ModuleX"))
                Dim comments As String = ""
                comments = "Purchase Voucher : " & GetDsValue(dsVoucher, "VoucherNumber") &
                           "S/N No : " & GetDsValue(dsVoucher, "SerialNumber") &
                           "Expiry Date : " & GetDsValue(dsVoucher, "ExpiryDate") &
                           "Amount : " & Format2Num(pValueBase)

                cmdSql.Parameters.Add(New SqlParameter("@txtComments", SqlDbType.NVarChar)).Value = Strings.Left(comments, pGetFieldLength(dsFieldLength, "Comments"))
                cmdSql.Parameters.Add(New SqlParameter("@txtStaffID", SqlDbType.NVarChar)).Value = Strings.Left(vpStaffId, pGetFieldLength(dsFieldLength, "StaffID"))
                cmdSql.Parameters.Add(New SqlParameter("@txtStaff", SqlDbType.NVarChar)).Value = Strings.Left(vpStaffId, pGetFieldLength(dsFieldLength, "Staff"))

                cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal)).Value = initSqlCode

                ' Execute Query
                cmdSql.ExecuteNonQuery()
                Call cls00Common.pProcessNullFields("m18MemberActivity", vpConnStr, "code=" & initSqlCode)

                ' Close Connection
                If (conn.State = ConnectionState.Open) Then
                    conn.Close()
                End If
            Catch ex As Exception
                Throw ex
            End Try
        End If
    End Sub

    Private Sub pUpdateHPHS(ByVal pAction As String, ByVal pHP_AC As String, ByVal pDocDate As String, ByVal docuID As String, ByVal docuCode As Decimal)
        Dim ds05Amortization As DataSet = cls00Connection.getDataSetZW("SELECT * FROM HPAmortiseM01 WHERE HP_AC='" & cls00Regional.String_Filter(pHP_AC) & "'")
        If RowCount(ds05Amortization) > 0 Then
            If pAction = "U" Then
                Dim pVoucherNumber As String = ""
                Dim pCreditLedger As String = ""
                Dim pDebitLedger As String = ""
                Dim pComments As String = "Amortization for " & pHP_AC

                ' HPAA
                If Val(GetDsValue(ds05Amortization, "AdmBalDef")) <> 0 Then
                    pCreditLedger = GSHPAmoDefAddCommLedger
                    pDebitLedger = GSHPAmoAddCommLedger

                    Call cls05HP.m05Amortization_pGenerateJournalVoucherHeader(pVoucherNumber, pDocDate, pComments, "RECV", docuID, docuCode, "HP-Amor-Sett-Admin", pHP_AC)
                    Call cls05HP.m05Amortization_pGenerateJournalVoucherDetail(pVoucherNumber, "HPAA", pHP_AC, pCreditLedger, "", cls02COA.COA_LedgerName(pCreditLedger, ""), vppCurrBase, 1, Val(GetDsValue(ds05Amortization, "AdmBalDef")), 0)
                    Call cls05HP.m05Amortization_pGenerateJournalVoucherDetail(pVoucherNumber, "DIST", pHP_AC, pDebitLedger, "", cls02COA.COA_LedgerName(pDebitLedger, ""), vppCurrBase, 1, 0, Val(GetDsValue(ds05Amortization, "AdmBalDef")))
                    Call cls02Jrnv.m02Jrnv_UpdateByVoucherNumber(pVoucherNumber)
                End If

                ' HPAF
                If Val(GetDsValue(ds05Amortization, "FinBalDef")) <> 0 Then
                    pCreditLedger = GSHPAmoDefFinCommLedger
                    pDebitLedger = GSHPAmoFinCommLedger

                    Call cls05HP.m05Amortization_pGenerateJournalVoucherHeader(pVoucherNumber, pDocDate, pComments, "RECV", docuID, docuCode, "HP-Amor-Sett-Finance", pHP_AC)
                    Call cls05HP.m05Amortization_pGenerateJournalVoucherDetail(pVoucherNumber, "HPAF", pHP_AC, pCreditLedger, "", cls02COA.COA_LedgerName(pCreditLedger, ""), vppCurrBase, 1, Val(GetDsValue(ds05Amortization, "FinBalDef")), 0)
                    Call cls05HP.m05Amortization_pGenerateJournalVoucherDetail(pVoucherNumber, "DIST", pHP_AC, pDebitLedger, "", cls02COA.COA_LedgerName(pDebitLedger, ""), vppCurrBase, 1, 0, Val(GetDsValue(ds05Amortization, "FinBalDef")))
                    Call cls02Jrnv.m02Jrnv_UpdateByVoucherNumber(pVoucherNumber)
                End If

                ' HPAL
                If Val(GetDsValue(ds05Amortization, "LoanBalDef")) <> 0 Then
                    pCreditLedger = GSHPAmoDefLoanCommLedger
                    pDebitLedger = GSHPAmoLoanCommLedger

                    Call cls05HP.m05Amortization_pGenerateJournalVoucherHeader(pVoucherNumber, pDocDate, pComments, "RECV", docuID, docuCode, "HP-Amor-Sett-Loan", pHP_AC)
                    Call cls05HP.m05Amortization_pGenerateJournalVoucherDetail(pVoucherNumber, "HPAL", pHP_AC, pCreditLedger, "", cls02COA.COA_LedgerName(pCreditLedger, ""), vppCurrBase, 1, Val(GetDsValue(ds05Amortization, "LoanBalDef")), 0)
                    Call cls05HP.m05Amortization_pGenerateJournalVoucherDetail(pVoucherNumber, "DIST", pHP_AC, pDebitLedger, "", cls02COA.COA_LedgerName(pDebitLedger, ""), vppCurrBase, 1, 0, Val(GetDsValue(ds05Amortization, "LoanBalDef")))
                    Call cls02Jrnv.m02Jrnv_UpdateByVoucherNumber(pVoucherNumber)
                End If
            Else
                Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT Code, VoucherNumber FROM m02Jrnv WHERE DocuType='RECV' AND DocuID='" & cls00Regional.String_Filter(docuID) & "' 
                                                                     AND DocuSubType IN ('HP-Amor-Sett-Admin', 'HP-Amor-Sett-Finance', 'HP-Amor-Sett-Loan') AND DocuSubID='" & cls00Regional.String_Filter(pHP_AC) & "'")

                    For i = 0 To RowCount(dsTmp) - 1
                        If Global.z02Jrnv.m02Jrnv.m02Jrnv_Reverse(Val(GetDsValue(dsTmp, "code", i)), False, New z00DocuKey(docuID, "RECV")) Then
                            cls00Connection.UpdateData("UPDATE m02Jrnv SET PostStatus='V' WHERE CODE=" & Val(GetDsValue(dsTmp, "code", i)))
                            cls00Connection.UpdateData("DELETE FROM m02JrnvDet WHERE VoucherNumber='" & cls00Regional.String_Filter(GetDsValue(dsTmp, "VoucherNumber", i)) & "'")
                        End If
                    Next
                End Using
            End If
        End If

    End Sub

    Public Function pIsChequeExist(ByVal pCheque As String, ByVal pCustomerCode As String, ByVal pCode As Integer) As Boolean
        pIsChequeExist = False

        Dim ds02Recv As DataSet
        ds02Recv = cls00Connection.getDataSet(" select * from m02recv where Cheque='" & pCheque & "' " &
                                              " and CustomerCode='" & pCustomerCode & "' and code <> " & pCode)
        If RowCount(ds02Recv) > 0 Then
            pIsChequeExist = True
        End If

    End Function

    Public Sub pAddAppsNotification(ByVal pHPAC As String, ByVal pDsDetail As DataSet, ByVal pDsHeader As DataSet, ByVal pAction As String, ByVal pSource As String)
        If Strings.Left(pSource, 2) = "HP" Then
            Dim dsTmp As DataSet = cls00Connection.getDataSetZW88("Select IsNull(B.WebLoginID,'') AS WebLoginIDAppsNotifaction,IsNull(B.WebLoginPassWord,'') AS WebLoginPassword,IsNull(B.WebAcctDisabled,0) AS WebAcctDisabledAppsNotifaction,B.NAME,A.remark,A.notes,A.ac_status,A.hp_status,A.set_status,A.lock_status,A.hp_ac_old,A.reg_no_old,A.rev,A.ic_no,A.ic_no_old,A.agmt_dt,A.no_inspd,A.no_ins,A.nxt_insdt,A.finance,A.agmt_type,A.AGMT_NO,act,a.ins_amt,exportdate,exporttime,bexportdt,bexporttm,cash_pr-dpay+a.interest-tot_inspd-a.rebate AS bal_os," _
            & "isnull(datediff(""d"", nxt_insdt, getdate()),0) as duedays, REPO_FEE , STOREFEE, INSURFEE, TRANSFEE, DISBFEE, REPAIRFEE, LEGALFEE, MISCFEE, CARDFEE, " _
            & "KNOCKFEE,OTH1FEE,OTH2FEE,OTH1LABEL,OTH2LABEL,remind_dt,sc4_dt,repolet_dt,repo_dt,sc5_dt,leg_dt,a.Set_dt,promise_dt,DOWNDEP,*,C.blockno,BD = CASE WHEN LEN(C.blockno) > 0 THEN 'Y' ELSE 'N' END FROM " & vpSqlDatabaseZW & ".dbo.hpmast01 A left outer join " & vpSqlDatabaseZW88 & ".dbo.hphire88 B on A.IC_NO=B.IC_NO left outer join " & vpSqlDatabaseZW & ".dbo.hpbveh01 C ON A.hp_ac=C.hp_ac WHERE Type='HP' and A.ac_status<>'V' AND A.hp_ac=N'" & pHPAC & "' ")
            If RowCount(dsTmp) = 0 Then Exit Sub

            If vpMod3602 And vpAppCompID <> "" Then
                If cls00Regional.String_Filter(GetDsValue(dsTmp, "WebLoginIDAppsNotifaction")) <> "" And cls00Regional.String_Filter(GetDsValue(dsTmp, "WebLoginPassword")) <> "" Then
                    If GetDsValue(dsTmp, "WebAcctDisabledAppsNotifaction") = False Then
                        Call pInsertAppsNotification(pHPAC, pDsDetail, pDsHeader, dsTmp, pAction, pSource)
                    End If
                End If
            End If
        ElseIf Strings.Left(pSource, 2) = "LU" Then
            Dim strSql = "SELECT
                              ISNULL(B.WebLoginID, '') AS WebLoginIDAppsNotifaction,
                              ISNULL(B.WebLoginPassWord, '') AS WebLoginPassword,
                              ISNULL(B.WebAcctDisabled, 0) AS WebAcctDisabledAppsNotifaction,
                              B.NAME,A.notes,A.REG_NO,A.rev,A.ic_no,A.no_inspd,A.no_ins,A.finance,
                            *
                            FROM " & vpSqlDatabaseZW & ".dbo.HPLUMS01 A left outer join " & vpSqlDatabaseZW88 & ".dbo.hphire88 B on A.IC_NO=B.IC_NO
                            WHERE A.status<>'V' AND A.lu_ac=N'" & pHPAC & "' "
            Dim dsTmp As DataSet = cls00Connection.getDataSetZW88(strSql)
            If RowCount(dsTmp) = 0 Then Exit Sub

            If vpMod3602 And vpAppCompID <> "" Then
                If cls00Regional.String_Filter(GetDsValue(dsTmp, "WebLoginIDAppsNotifaction")) <> "" And cls00Regional.String_Filter(GetDsValue(dsTmp, "WebLoginPassword")) <> "" Then
                    If GetDsValue(dsTmp, "WebAcctDisabledAppsNotifaction") = False Then
                        Call pInsertAppsNotification(pHPAC, pDsDetail, pDsHeader, dsTmp, pAction, pSource)
                    End If
                End If
            End If
        ElseIf Strings.Left(pSource, 2) = "MI" Then
            Dim pVoucherNo = Strings.Left(pHPAC, InStrRev(pHPAC, "-") - 1).Trim
            Dim pDocRevNo = Strings.Right(pHPAC, pHPAC.Length - InStrRev(pHPAC, "-")).Trim
            Dim strSql = "SELECT
                              ISNULL(B.WebLoginID, '') AS WebLoginIDAppsNotifaction,
                              ISNULL(B.WebLoginPassWord, '') AS WebLoginPassword,
                              ISNULL(B.WebAcctDisabled, 0) AS WebAcctDisabledAppsNotifaction,
                              B.NAME,A.ins_reg_no as Reg_No,A.ins_reg_rev AS rev,A.ins_ic_no AS IC_NO,
                            *
                            FROM " & vpSqlDatabaseZW & ".dbo.HPDOCU01 A left outer join " & vpSqlDatabaseZW88 & ".dbo.hphire88 B on A.ins_ic_no=B.IC_NO
                            WHERE A.d_status<>'V' AND A.DOCU_NO=N'" & pVoucherNo & "' AND A.docu_rev='" & pDocRevNo & "' "
            Dim dsTmp As DataSet = cls00Connection.getDataSetZW88(strSql)
            If RowCount(dsTmp) = 0 Then Exit Sub

            If vpMod3602 And vpAppCompID <> "" Then
                If cls00Regional.String_Filter(GetDsValue(dsTmp, "WebLoginIDAppsNotifaction")) <> "" And cls00Regional.String_Filter(GetDsValue(dsTmp, "WebLoginPassword")) <> "" Then
                    If GetDsValue(dsTmp, "WebAcctDisabledAppsNotifaction") = False Then
                        Call pInsertAppsNotification(pHPAC, pDsDetail, pDsHeader, dsTmp, pAction, pSource)
                    End If
                End If
            End If
        End If

    End Sub

    Public Sub pInsertAppsNotification(ByVal pHPAC As String, ByVal pDsDetail As DataSet, ByVal pDsHeader As DataSet, ByVal pDsHPMast As DataSet, ByVal pAction As String, ByVal pSource As String)

        Dim intSqlCode As Integer = cls00Common.InitSqlCode("m36AppsNotification", "DocNo", "EntryStaff", vpStaffId, vpConnStr)
        If intSqlCode = 0 Then Exit Sub

        If DBSetNull2Zero("m36AppsNotification", "Code", intSqlCode, vpConnStr) = False Then MsgBox("NUMBER NULL TO 0 ERROR !")

        Dim conn As New SqlConnection(vpConnStr)

        Try
            If Trim(cls00Common.pGetFiledValue("HPHIRE88", "WebAcctToken", "IC_NO", GetDsValue(pDsHPMast, "IC_NO"), vpConnStrZW88)).Length = 0 Then
                Exit Sub
            End If

            Dim strSql As String = " UPDATE m36AppsNotification SET " &
                                    " NotificationDate=GetDate()," &
                                    " ModuleX=@txtModuleX," &
                                    " DocNo=@txtDocNo," &
                                    " RegNo=@txtRegNo," &
                                    " Rev=@txtRev  ," &
                                    " NotificationMsg=@txtNotificationMsg  ," &
                                    " NotificationTitle=@txtNotificationTitle  ," &
                                    " TotalDevice=@txtTotalDevice  ," &
                                    " TotalSuccess=@txtTotalSuccess  ," &
                                    " TotalFail=@txtTotalFail  ," &
                                    " ICNo=@txtICNo  ," &
                                    " EntryStaff=@txtStaff, " &
                                    " EntryDate=GetDate(), " &
                                    " LastAddEditStaff=@txtStaff, " &
                                    " LastAddEditDate=GetDate() " &
                                    " WHERE Code =@Code "

            ' Establish Connection
            conn.Open()

            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()

            cmdSql.CommandText = strSql
            ' Add Parameters

            Dim strMsgPN As String = "", strModuleX As String = "", strRem As String = ""
            Dim pText As String = "", pTitle As String = ""
            Dim dsPNTemplate As DataSet
            Dim cheque As String = GetDsValue(pDsHeader, "cheque")

            cmdSql.Parameters.Add(New SqlParameter("@txtDocNo", SqlDbType.NVarChar)).Value = pHPAC
            cmdSql.Parameters.Add(New SqlParameter("@txtRegNo", SqlDbType.NVarChar)).Value = GetDsValue(pDsHPMast, "reg_no")
            cmdSql.Parameters.Add(New SqlParameter("@txtRev", SqlDbType.NVarChar)).Value = GetDsValue(pDsHPMast, "rev")
            cmdSql.Parameters.Add(New SqlParameter("@txtICNo", SqlDbType.NVarChar)).Value = GetDsValue(pDsHPMast, "IC_NO")

            Dim pModule = Strings.Left(pSource, 2)
            If pAction = "U" Then
                If cheque.Length >= 2 AndAlso cheque.Substring(cheque.Length - 2) = "-R" Then
                    dsPNTemplate = cls00Connection.getDataSet("SELECT * FROM m01PushNotificationTemplate WHERE PNDefault=1 AND Category='RECV-RTN-UPDATE' AND Module='" & pModule & "' ORDER BY Code")
                    strModuleX = pModule & "RecvRtnU"
                Else
                    dsPNTemplate = cls00Connection.getDataSet("SELECT * FROM m01PushNotificationTemplate WHERE PNDefault=1 AND Category='RECV-UPDATE' AND Module='" & pModule & "' ORDER BY Code")
                    strModuleX = pModule & "RecvU"
                End If
            Else
                If cheque.Length >= 2 AndAlso cheque.Substring(cheque.Length - 2) = "-R" Then
                    dsPNTemplate = cls00Connection.getDataSet("SELECT * FROM m01PushNotificationTemplate WHERE PNDefault=1 AND Category='RECV-RTN-REVERSE' AND Module='" & pModule & "' ORDER BY Code")
                    strModuleX = pModule & "RecvRtnR"
                Else
                    dsPNTemplate = cls00Connection.getDataSet("SELECT * FROM m01PushNotificationTemplate WHERE PNDefault=1 AND Category='RECV-REVERSE' AND Module='" & pModule & "' ORDER BY Code")
                    strModuleX = pModule & "RecvR"
                End If
            End If

            'DEFAULT CONTENT FROM TEMPLATE
            pText = GetDsValue(dsPNTemplate, "Contents")
            pTitle = GetDsValue(dsPNTemplate, "Title")

            Select Case pModule
                Case "HP"
                    pTitle = pTitle.Replace("[DueDate]", "" & Format(CDate(GetDsValue(pDsHeader, "ReceiptDate")), "dd/MM/yyyy") & "")
                    pTitle = pTitle.Replace("[DUEDATE]", "" & Format(CDate(GetDsValue(pDsHeader, "ReceiptDate")), "dd/MM/yyyy") & "")
                    pTitle = pTitle.Replace("[DueAmt]", "" & Format2Num(GetDsValue(pDsDetail, "AppliedBase"), 2) & "")
                    pTitle = pTitle.Replace("[DUEAMT]", "" & Format2Num(GetDsValue(pDsDetail, "AppliedBase"), 2) & "")
                    pTitle = pTitle.Replace("[RegNo]", "" & GetDsValue(pDsHPMast, "reg_no") & "")
                    pTitle = pTitle.Replace("[REGNO]", "" & GetDsValue(pDsHPMast, "reg_no") & "")
                    pTitle = pTitle.Replace("[AGMT_NO]", "" & GetDsValue(pDsHPMast, "AGMT_NO") & "")
                    pTitle = pTitle.Replace("[Agmt_No]", "" & GetDsValue(pDsHPMast, "AGMT_NO") & "")
                    pText = pText.Replace("[DueDate]", "" & Format(CDate(GetDsValue(pDsHeader, "ReceiptDate")), "dd/MM/yyyy") & "")
                    pText = pText.Replace("[HpAc]", "" & pHPAC & "")
                    pText = pText.Replace("[RegNo]", "" & GetDsValue(pDsHPMast, "reg_no") & "")
                    pText = pText.Replace("[REGNO]", "" & GetDsValue(pDsHPMast, "reg_no") & "")
                    pText = pText.Replace("[AGMT_NO]", "" & GetDsValue(pDsHPMast, "AGMT_NO") & "")
                    pText = pText.Replace("[Agmt_No]", "" & GetDsValue(pDsHPMast, "AGMT_NO") & "")
                    pText = pText.Replace("[DueAmt]", "" & Format2Num(GetDsValue(pDsDetail, "AppliedBase"), 2) & "")
                Case "LU"
                    pTitle = pTitle.Replace("[RECVAMT]", "" & Format2Num(GetDsValue(pDsDetail, "AppliedBase"), 2) & "")
                    pTitle = pTitle.Replace("[LuAc]", "" & pHPAC & "")
                    pText = pText.Replace("[RecvAmt]", "" & Format2Num(GetDsValue(pDsDetail, "AppliedBase"), 2) & "")
                    pText = pText.Replace("[LuAc]", "" & pHPAC & "")
                    pText = pText.Replace("[RegNo]", "" & GetDsValue(pDsHPMast, "reg_no") & "")
                    pText = pText.Replace("[RecvDate]", "" & Format(CDate(GetDsValue(pDsHeader, "ReceiptDate")), "dd/MM/yyyy") & "")
                Case "MI"
                    pTitle = pTitle.Replace("[RECVAMT]", "" & Format2Num(GetDsValue(pDsDetail, "AppliedBase"), 2) & "")
                    pTitle = pTitle.Replace("[PolicyNo]", "" & GetDsValue(pDsHPMast, "docu_policy") & "")
                    pText = pText.Replace("[RecvAmt]", "" & Format2Num(GetDsValue(pDsDetail, "AppliedBase"), 2) & "")
                    pText = pText.Replace("[PolicyNo]", "" & GetDsValue(pDsHPMast, "docu_policy") & "")
                    pText = pText.Replace("[RegNo]", "" & GetDsValue(pDsHPMast, "reg_no") & "")
                    pText = pText.Replace("[RecvDate]", "" & Format(CDate(GetDsValue(pDsHeader, "ReceiptDate")), "dd/MM/yyyy") & "")
            End Select

            strMsgPN = pText
            strMsgPN = strMsgPN.Replace(vbCr, "\n")
            strMsgPN = strMsgPN.Replace(vbLf, "\n")
            strMsgPN = strMsgPN.Replace(vbCrLf, "\n")

            cmdSql.Parameters.Add(New SqlParameter("@txtModuleX", SqlDbType.NVarChar)).Value = strModuleX
            cmdSql.Parameters.Add(New SqlParameter("@txtNotificationMsg", SqlDbType.NVarChar)).Value = pText
            cmdSql.Parameters.Add(New SqlParameter("@txtNotificationTitle", SqlDbType.NVarChar)).Value = pTitle
            cmdSql.Parameters.Add(New SqlParameter("@txtStaff", SqlDbType.NVarChar)).Value = vpStaffId
            cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal)).Value = intSqlCode

            'PUSH NOTIFICATIONS
            Try
                Dim message As String = "{""json"":""{action:'send',modulex:'" & strModuleX & "',title:'" & pTitle & "',message:'" & strMsgPN & "',target:[{appid:'MT-ZOOMM',userid:['" & GetDsValue(pDsHPMast, "IC_NO") & "']}]}""}"
                Dim result As String = cls00Common.pWebRequest("https://wcfnotification.zoommapps.com/Service.svc/wsMsg", "POST", message, Nothing, "application/json")
                Dim resultObj As Hashtable = New JavaScriptSerializer().Deserialize(Of Hashtable)(result)
                Dim TotalDevice As Decimal = 0, TotalSuccess As Decimal = 0, TotalFail As Decimal = 0

                If resultObj("wsMsgResult").ToString().Equals("No Record Found") Then
                    cmdSql.Parameters.Add(New SqlParameter("@txtTotalSuccess", SqlDbType.Decimal)).Value = 0
                    cmdSql.Parameters.Add(New SqlParameter("@txtTotalDevice", SqlDbType.Decimal)).Value = 0
                    cmdSql.Parameters.Add(New SqlParameter("@txtTotalFail", SqlDbType.Decimal)).Value = 0
                Else
                    Dim wsMsgResultSuccess As Hashtable = New JavaScriptSerializer().Deserialize(Of Hashtable)(resultObj("wsMsgResult").ToString())
                    Dim wsMsgResultFailure As Hashtable = New JavaScriptSerializer().Deserialize(Of Hashtable)(resultObj("wsMsgResult").ToString())
                    If wsMsgResultSuccess.ContainsKey("success") Then
                        Dim success As Integer = wsMsgResultSuccess("success")
                        If success > 0 Then
                            TotalSuccess = success
                        Else
                            TotalSuccess = 0
                        End If
                    End If

                    If wsMsgResultFailure.ContainsKey("failure") Then
                        Dim failure As Integer = wsMsgResultFailure("failure")
                        If failure > 0 Then
                            TotalFail = failure
                        Else
                            TotalFail = 0
                        End If
                    End If

                    cmdSql.Parameters.Add(New SqlParameter("@txtTotalSuccess", SqlDbType.Decimal)).Value = TotalSuccess
                    cmdSql.Parameters.Add(New SqlParameter("@txtTotalDevice", SqlDbType.Decimal)).Value = TotalSuccess + TotalFail
                    cmdSql.Parameters.Add(New SqlParameter("@txtTotalFail", SqlDbType.Decimal)).Value = TotalFail
                End If
            Catch ex As Exception
                cmdSql.Parameters.Add(New SqlParameter("@txtTotalSuccess", SqlDbType.Decimal)).Value = 0
                cmdSql.Parameters.Add(New SqlParameter("@txtTotalDevice", SqlDbType.Decimal)).Value = 0
                cmdSql.Parameters.Add(New SqlParameter("@txtTotalFail", SqlDbType.Decimal)).Value = 0
            End Try
            dsPNTemplate.Clear()
            dsPNTemplate.Dispose()

            ' Execute Query
            cmdSql.ExecuteNonQuery()

        Catch ex As Exception
            Throw ex
        Finally
            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        End Try
    End Sub

    Public Sub m02Recv_REDC_Reverse(ByVal pVoucherNumber As String)
        Dim ds02Sales As DataSet = cls00Connection.getDataSet("SELECT VoucherNumber, CODE FROM m02Sales WHERE Source='REDC' And SourceRef='" & cls00Regional.String_Filter(pVoucherNumber) & "' ORDER BY Code DESC ")
        If RowCount(ds02Sales) > 0 Then
            Dim CODE As Decimal = Val(GetDsValue(ds02Sales, "CODE"))
            Call m02Recv_REDC_ReverseOffsetJrnv(GetDsValue(ds02Sales, "VoucherNumber"))
            Call Global.Z02Sales.M02SALES_REVERSE(CODE, False)
            cls00Connection.UpdateData("UPDATE m02Sales SET PostStatus='V', SourceRef='', SourceSQLID='' WHERE CODE=" & CODE)
        End If

        ds02Sales.Clear()
        ds02Sales.Dispose()
    End Sub

    Private Sub m02Recv_REDC_ReverseOffsetJrnv(ByVal pVoucherNumber As String)
        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT DISTINCT A.CODE FROM m02Jrnv A INNER JOIN m02JrnvDet B ON A.VoucherNumber=B.VoucherNumber WHERE " &
                                                          "B.Sub='ARIN' And B.RefType='" & cls00Regional.String_Filter(pVoucherNumber) & "' ")

        If RowCount(dsTmp) > 0 Then
            For i = 0 To RowCount(dsTmp) - 1
                Call cls00Connection.UpdateData("UPDATE m02Jrnv SET StaffID='' WHERE CODE=" & Val(GetDsValue(dsTmp, "CODE", i)))
                Call Global.z02Jrnv.m02Jrnv_Reverse(Val(GetDsValue(dsTmp, "CODE", i)), False)
                Call cls00Connection.UpdateData("UPDATE m02Jrnv SET PostStatus='V' WHERE CODE=" & Val(GetDsValue(dsTmp, "CODE", i)))
            Next
        End If

        dsTmp.Clear()
        dsTmp.Dispose()
    End Sub

    Private Function isDocuTypeRelatedInfoCanUpdateReverse(ByVal voucherNumber As String, ByVal action As String, ByVal isPrompt As Boolean) As Boolean

        Dim subCodeList As String = "'BDAV'"

        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m02RecvDet WHERE VoucherNumber='" & voucherNumber & "' AND SubCode IN (" & subCodeList & ")")
            For i = 0 To RowCount(dsTmp) - 1
                Select Case GetDsValue(dsTmp, "SubCOde", i)
                    Case "BDAV"
                        If action = "U" Then
                            Return cls02Payv.IsUpdatable(CDate(cls00Common.pGetFiledValue("hpblok01", "Due_1st", "blockno", GetDsValue(dsTmp, "RefType", i), vpConnStrZW)), isPrompt)
                        End If
                        Using dsPayv As DataSet = cls00Connection.getDataSet("
                            SELECT Code FROM m02Payv 
                            WHERE DocuType='RECV' AND DocuSubType='BDAV' AND DocuID='" & cls00Regional.String_Filter(GetDsValue(dsTmp, "VoucherNumber", i)) & "' AND DocuSubID='" & cls00Regional.String_Filter(GetDsValue(dsTmp, "RefType", i)) & "'")
                            If RowCount(dsPayv) > 0 Then
                                Return cls02Payv.IsReversable(Val(GetDsValue(dsPayv, "Code")), isPrompt)
                            End If
                        End Using
                End Select
            Next
        End Using

        Return True

    End Function

    Public Sub m02Recv_Update(ByVal PCODE As String)
        m02Recv_Update(PCODE, True)
    End Sub
    Public Sub m02Recv_Update(ByVal PCODE As String, Optional ByVal showDialog As Boolean = True)
        m02Recv_Update(PCODE, showDialog, New z00DocuKey("", ""))
    End Sub
    Public Sub m02Recv_Update(ByVal PCODE As String, ByVal showDialog As Boolean, pDocuKey As z00DocuKey)
        Dim DsTemp As New DataSet
        DsTemp = cls00Connection.getDataSet("select * from m02recv where code=" & PCODE)
        If RowCount(DsTemp) <= 0 Then
            vpError = True
            Exit Sub
        End If

        Dim strVoucherNumber As String, strErrorCode As String = "", LCode As Integer

        If GetDsValue(DsTemp, "PostStatus") <> "O" Then
            vpError = True
            Exit Sub
        End If

        strVoucherNumber = GetDsValue(DsTemp, "VoucherNumber")
        LCode = PCODE
        strVoucherNumber = GetDsValue(DsTemp, "VoucherNumber")
        Dim DocuId = GetDsValue(DsTemp, "DocuID")
        Dim DocuType = GetDsValue(DsTemp, "DocuType")
        Dim DocuSubType = GetDsValue(DsTemp, "DocuSubType")
        If cls00AcctDocu.IsAccountsOperationBlock(DocuType, DocuSubType, DocuId, "RECV", PCODE) = True Then
            If (DocuType <> pDocuKey.DocuType And DocuId <> pDocuKey.DocuID) Then
                If cls00Common.B4ReverseCheckDocuType("U", "Receipt", GetDsValue(DsTemp, "VoucherNumber"), GetDsValue(DsTemp, "DocuType"), GetDsValue(DsTemp, "DocuID"), "") = True Then GoTo ExitFunction
            End If
        End If
        If cls00Regional.Period_RVLOCKE(GetDsValue(DsTemp, "CalendarPeriod")) = "Y" Then
            If showDialog Then MsgBox("This Calendar Period is LOCKED for AMEND!", vbCritical)
            vpError = True
            GoTo ExitFunction 'Exit Sub
        End If
        If cls02GL.UpdateCheck(strVoucherNumber, "RECV", strErrorCode) = False Then
            If showDialog Then MsgBox("You CANNOT UPDATE this one!" & vbCrLf &
                     cls02GL.UpdateCheckError(strErrorCode), vbCritical)
            vpError = True
            GoTo ExitFunction 'Exit Sub
        End If

        If Vehicle_UpdateCheck(strVoucherNumber) = False Then
            vpError = True
            Exit Sub
        End If

        If Vehicle_LockStatusCheck(strVoucherNumber) = False Then
            vpError = True
            Exit Sub
        End If

        If Not isDocuTypeRelatedInfoCanUpdateReverse(strVoucherNumber, "U", showDialog) Then
            vpError = True
            Exit Sub
        End If

        If Not vppAllowBackDateAddDeposit Then
            Dim depo As String = cls02Deposit.m02DepositTransDate_isGreater("RECV", strVoucherNumber)
            If depo <> "" Then
                MsgBox("You CANNOT Update this Receipt !!" & Chr(13) & Chr(13) & " This is not the last transaction for Deposit " & depo, vbCritical)
                Exit Sub
            End If
        End If

        Dim strSql As String = "", dsCheckAP As DataSet = Nothing
        strSql = "SELECT * FROM m02Sales WHERE VoucherNumber IN(SELECT RefType FROM m02RecvDet WHERE SubCode = 'ARIN' AND VoucherNumber = '" & strVoucherNumber & "') AND PostStatus <> 'P' "
        dsCheckAP = cls00Connection.getDataSet(strSql, vpConnStr)
        If RowCount(dsCheckAP) > 0 Then
            If showDialog Then MsgBox("You CANNOT UPDATE Receipt Voucher " & strVoucherNumber & Chr(10) & Chr(13) & "The Sales Applied Status is NOT 'P'")
            vpError = True
            Exit Sub
        End If


        If vpMod0501 Then
            Dim dsDet As New DataSet
            If vpMod0536 Then
                dsDet = cls00Connection.getDataSet("select A.RefType,A.SubCode from m02RecvDet A  left join " & vpSqlDatabaseZW & ".dbo.HPFLOT01 C on A.RefType=C.FlotID  where A.VoucherNumber=N'" & cls00Regional.String_Filter(GetDsValue(DsTemp, "VoucherNumber")) & "' and  A.SubCode='FLOT'  and C.Lock_Status='L' ")
                If RowCount(dsDet) > 0 Then
                    If showDialog Then MsgBox("Floor Stock Out " & GetDsValue(dsDet, "RefType") & " is Locked!" & vbCrLf & "You cannot UPDATE.")
                    vpError = True
                    Exit Sub
                End If
            End If
            If vpMod0535 Then
                dsDet = cls00Connection.getDataSet("select A.RefType,A.SubCode from m02RecvDet A left join " & vpSqlDatabaseZW & ".dbo.hpflin01 B on A.RefType=B.FlinID  where A.VoucherNumber=N'" & cls00Regional.String_Filter(GetDsValue(DsTemp, "VoucherNumber")) & "' and A.SubCode='FLIN' and  B.Lock_Status='L'  ")
                If RowCount(dsDet) > 0 Then
                    If showDialog Then MsgBox("Floor Stock In " & GetDsValue(dsDet, "RefType") & " is Locked!" & vbCrLf & "You cannot UPDATE.")
                    vpError = True
                    Exit Sub
                End If
            End If
            dsDet.Dispose()
        End If

        If RowCount(DsTemp) = 1 Then
            If Val(DsTemp.Tables(0).Rows(0)!BaseAmount.ToString) <> Val(DsTemp.Tables(0).Rows(0)!AppliedBase.ToString) Then
                If showDialog Then Call MsgBox("You CANNOT UPDATE Receipt Voucher " & strVoucherNumber & Chr(13) & Chr(13) & "The Base Amount is NOT EQUAL TO Applied Amount!" & Chr(13) & Chr(13) & "Base Amount" & Chr(9) & Format(Val(DsTemp.Tables(0).Rows(0)!BaseAmount.ToString), "00,000.00") _
                            & Chr(13) & "Applied Amount" & Chr(9) & Format(Val(DsTemp.Tables(0).Rows(0)!AppliedBase.ToString), "00,000.00") & Chr(13) & "Difference" & Chr(9) & Format(Val(DsTemp.Tables(0).Rows(0)!BaseAmount.ToString) - Val(DsTemp.Tables(0).Rows(0)!AppliedBase.ToString), "00,000.00"), vbCritical)
                vpError = True
                GoTo ExitFunction 'Exit Sub
            End If
            Dim DS As New DataSet
            DS = cls00Connection.getDataSet("SELECT BankId, Bank, Branch, Currency FROM m02Bank where bankid='" & GetDsValue(DsTemp, "BANKID") & "' ")
            Dim BANKCURR As String = GetDsValue(DS, "Currency")
            DS.Clear()
            DS.Dispose()
            If Trim$(BANKCURR) = Trim$(vppCurrAr) And Trim$(GetDsValue(DsTemp, "ChequeCurrency")) = Trim$(vppCurrAr) And Val(DsTemp.Tables(0).Rows(0)!BaseAmount.ToString) <> Val(DsTemp.Tables(0).Rows(0)!ChequeAmount.ToString) Then
                If showDialog Then Call MsgBox("You CANNOT UPDATE Receipt Voucher " & strVoucherNumber & Chr(10) & Chr(13) & "The Base Amount is NOT EQUAL TO Cheque Amount!" & Chr(13) & Chr(13) & "Base Amount" & Chr(9) & Format(Val(DsTemp.Tables(0).Rows(0)!BaseAmount.ToString), "00,000.00") _
                            & Chr(13) & "Cheque Amount" & Chr(9) & Format(Val(DsTemp.Tables(0).Rows(0)!ChequeAmount.ToString), "00,000.00") & Chr(13) & "Difference" & Chr(9) & Format(Val(DsTemp.Tables(0).Rows(0)!BaseAmount.ToString) - Val(DsTemp.Tables(0).Rows(0)!ChequeAmount.ToString), "00,000.00"), vbCritical)
                vpError = True
                GoTo ExitFunction 'Exit Sub
            End If
        End If

        If GetDsValue(DsTemp, "vouchernumber") Like "SY*" Then
            If showDialog Then MsgBox("You can not UPDATE a TEMP Receipt!", vbCritical)
            vpError = True
            GoTo ExitFunction 'Exit Sub
        End If

        Dim dsAllDet As DataSet = cls00Connection.getDataSet("select * from m02Recvdet where vouchernumber = '" & strVoucherNumber & "' and itemcode = 'UNEARNED' ")
        If RowCount(dsAllDet) > 0 Then
            Dim dsCheck As DataSet
            For i = 0 To RowCount(dsAllDet) - 1
                dsCheck = cls00Connection.getDataSetZW("select * from HPLNREL01 where HP_AC = '" & cls00Regional.String_Filter(GetDsValue(dsAllDet, "RefType", i)) & "' and SUBCODE='HPLN' and SubClass = 'UNEARNED' ")
                If RowCount(dsCheck) > 0 Then
                    If showDialog Then MsgBox("You CANNOT UPDATE Payment Voucher " & strVoucherNumber & Chr(10) & Chr(13) & "Please Check auto generate record in DETAIL.")
                    vpError = True
                    Exit Sub
                End If
            Next
        End If

        If showDialog = True Then
            If MsgBox("Are you sure that you want to " & Chr(13) & Chr(13) & "[UPDATE STATUS] for Receipt Voucher " & strVoucherNumber & "?", vbYesNo + vbDefaultButton1) = vbNo Then GoTo ExitFunction
        End If

        ' Update Receipt voucher
        cls00Connection.UpdateData("UPDATE m02Recv SET URCST='U' WHERE Code = " & PCODE & "  ", vpConnStr)
        cls00Connection.UpdateData("UPDATE m02Recv SET PostStatus='P', LastAddEditStaff='" & vpStaffId & "', LastAddEdit = getDate() WHERE Code = " & LCode & "  ", vpConnStr)

        Try
            Dim dsDist As New DataSet
            dsDist = pRecDist(strVoucherNumber)

            '[Jackson] ST201402-000230 28022014
            'Get List of HP_AC
            Dim vLstHP_AC As New List(Of String)

            Dim i As Integer
            Dim vPCalPLStockIDList As New List(Of String)
            For i = 0 To dsDist.Tables(0).Rows.Count - 1
                Call Update_RECV(DsTemp, dsDist, "U", i)
                'For every VE* subcode, append with RefType/StockID
                If Left(GetDsValue(dsDist, "SubCode", i), 2) = "VE" Then
                    'If List does not contains RefType
                    If Not vPCalPLStockIDList.Contains(GetDsValue(dsDist, "RefType", i)) Then
                        'Add RefType to List
                        vPCalPLStockIDList.Add(GetDsValue(dsDist, "RefType", i))
                    End If
                End If

                'If SubCode is AG* then
                If Left(GetDsValue(dsDist, "SubCode", i), 2) = "AG" Then
                    'Ensure it does not already exists in the list
                    If vLstHP_AC.Contains(cls00Regional.String_Filter(GetDsValue(dsDist, "RefType", i))) = False And cls00Regional.String_Filter(GetDsValue(dsDist, "RefType", i)) <> "" Then
                        'Add to List
                        vLstHP_AC.Add(cls00Regional.String_Filter(GetDsValue(dsDist, "RefType", i)))
                    End If
                End If
            Next i

            'INSERT m02Sales AND m02SalesDet FOR DISCOUNT NOTES
            If vpMod0270 = True Then
                Dim dsDist_ForDiscountNote As New DataSet
                dsDist_ForDiscountNote = pRecDist_ForDiscountNote(strVoucherNumber)
                If RowCount(dsDist_ForDiscountNote) <> 0 Then
                    Call m02Recv_GenerateDiscountNotes(dsDist_ForDiscountNote, DsTemp)
                End If
                dsDist_ForDiscountNote.Clear()
                dsDist_ForDiscountNote.Dispose()
            End If

            'For each Element in  not an empty List
            If vPCalPLStockIDList.Count <> 0 Then
                For Each StockID In vPCalPLStockIDList
                    'Execute Calculate PL
                    cls05VT.PCalPL(StockID, "", "", "")
                Next
            End If
            vPCalPLStockIDList.Clear()

            'For each HP AC found in the list
            If vLstHP_AC.Count <> 0 Then
                Dim vSqlStr As String = "SELECT HP_AC,AC_STATUS FROM HPAGMAST01 WHERE 1=1 "
                Dim vSqlStrAppend As String = ""
                vSqlStrAppend = "AND ("
                For Each vHPAC In vLstHP_AC
                    'Execute Calculate PL
                    vSqlStrAppend = vSqlStrAppend & " HP_AC = '" & cls00Regional.String_Filter(vHPAC) & "' OR "
                Next
                If Strings.Right(vSqlStrAppend, 3) = "OR " Then vSqlStrAppend = Strings.Left(vSqlStrAppend, vSqlStrAppend.Length - 3)
                vSqlStrAppend = vSqlStrAppend & ")"
                'Get Dataset of HP_AC with AC_STATUS
                Dim vDsHPACStatus As DataSet = cls00Connection.getDataSetZW(vSqlStr & vSqlStrAppend)
                Dim x As Integer
                If vDsHPACStatus.Tables(0).Rows.Count > 0 Then
                    For x = 0 To vDsHPACStatus.Tables(0).Rows.Count - 1
                        'Check if HP_AC case is not already closed
                        If GetDsValue(vDsHPACStatus, "AC_STATUS", x) <> "C" Then
                            cls05HAG.pCheckPayvRecvAutoClose(cls00Regional.String_Filter(GetDsValue(vDsHPACStatus, "HP_AC", x)))
                        End If
                    Next x
                End If
                vDsHPACStatus.Clear()
                vDsHPACStatus.Dispose()

            End If

            vLstHP_AC.Clear()
            '[Jackson/] ST201402-000230 28022014
            cls02GL.pFAction(PCODE, "U", "RECV", showDialog)

            'Save the Action to Event Log
            If vppSysEventLog = "Y" Then
                Call cls07Maintain.EventLog_Insert(vpStaffId, "RECV", GetDsValue(DsTemp, "VoucherNumber"), "UPDATE", Now, GetDsValue(DsTemp, "ChequeAmount"), GetDsValue(DsTemp, "BaseAmount"), 0, GetDsValue(DsTemp, "CustomerCode"), "", PCODE)
            End If

            dsDist.Clear()
            dsDist.Dispose()
            DsTemp.Clear()
            DsTemp.Dispose()
            cls00Connection.UpdateData("UPDATE m02Recv SET URCST='C' WHERE Code = " & PCODE & "  ", vpConnStr)
        Catch ex As Exception
            If showDialog Then MsgBox("<f02Recv.btnUpdate_Click> " & ex.Message)
        Finally
            Dim tempDs As DataSet = cls00Connection.getDataSet("select 1 from m02Recv where Code = " & PCODE & " and URCST<>'C'", vpConnStr)
            If RowCount(tempDs) > 0 Then
                Call m02Recv_Reverse(PCODE, showDialog)
                If showDialog Then MsgBox("Update Error. Please try again.")
            End If
        End Try
ExitFunction:
    End Sub
    Public Sub m02Recv_Reverse(ByVal PCODE As String)
        m02Recv_Reverse(PCODE, True)
    End Sub
    Public Sub m02Recv_Reverse(ByVal PCODE As String, Optional ByVal pPrompt As Boolean = True)
        m02Recv_Reverse(PCODE, pPrompt, False, New z00DocuKey)
    End Sub
    Public Sub m02Recv_Reverse(ByVal PCODE As String, ByVal pPrompt As Boolean, ByRef pResult As Boolean, pDocuKey As z00DocuKey)
        Dim DsTemp As New DataSet
        DsTemp = cls00Connection.getDataSet("select * from m02recv where code=" & PCODE)
        If RowCount(DsTemp) <= 0 Then Exit Sub
        Dim strVoucherNumber As String
        strVoucherNumber = GetDsValue(DsTemp, "VoucherNumber")
        Dim DocuId = GetDsValue(DsTemp, "DocuID")
        Dim DocuType = GetDsValue(DsTemp, "DocuType")
        Dim DocuSubType = GetDsValue(DsTemp, "DocuSubType")
        If cls00AcctDocu.IsAccountsOperationBlock(DocuType, DocuSubType, DocuId, "RECV", PCODE) = True Then
            If (DocuType <> pDocuKey.DocuType And DocuId <> pDocuKey.DocuID) Then
                If cls00Common.B4ReverseCheckDocuType("R", "Receipt", GetDsValue(DsTemp, "VoucherNumber"), GetDsValue(DsTemp, "DocuType"), GetDsValue(DsTemp, "DocuID"), "") = True Then GoTo ExitFunction
            End If
        End If
        If GetDsValue(DsTemp, "PostStatus") <> "P" Then GoTo ExitFunction

        If cls00Regional.Period_RVLOCKE(GetDsValue(DsTemp, "CalendarPeriod")) = "Y" Then
            If pPrompt Then MsgBox("This Calendar Period is LOCKED for AMEND!", vbCritical)
            Exit Sub
        End If

        If GetDsValue(DsTemp, "donationrecv") <> "" Then
            If pPrompt Then MsgBox("Can not Reverse this DonationReceipt", vbCritical)
            Exit Sub
        End If

        If Vehicle_LockStatusCheck(strVoucherNumber) = False Then
            Exit Sub
        End If

        If Not isDocuTypeRelatedInfoCanUpdateReverse(strVoucherNumber, "R", pPrompt) Then
            Exit Sub
        End If

        If Not vppAllowBackDateAddDeposit Then
            Dim depo As String = cls02Deposit.m02DepositTransDate_isGreater("RECV", strVoucherNumber)
            If depo <> "" Then
                MsgBox("You CANNOT Reverse this Receipt !!" & Chr(13) & Chr(13) & " This is not the last transaction for Deposit " & depo, vbCritical)
                Exit Sub
            End If
        End If

        If vpMod0501 Then
            Dim dsDet As New DataSet
            If vpMod0536 Then
                dsDet = cls00Connection.getDataSet("select A.RefType,A.SubCode from m02RecvDet A  left join " & vpSqlDatabaseZW & ".dbo.HPFLOT01 C on A.RefType=C.FlotID  where A.VoucherNumber=N'" & cls00Regional.String_Filter(GetDsValue(DsTemp, "VoucherNumber")) & "' and  A.SubCode='FLOT'  and C.Lock_Status='L' ")
                If RowCount(dsDet) > 0 Then
                    MsgBox("Floor Stock Out " & GetDsValue(dsDet, "RefType") & " is Locked!" & vbCrLf & "You cannot UPDATE.")
                    Exit Sub
                End If
            End If
            If vpMod0535 Then
                dsDet = cls00Connection.getDataSet("select A.RefType,A.SubCode from m02RecvDet A left join " & vpSqlDatabaseZW & ".dbo.hpflin01 B on A.RefType=B.FlinID  where A.VoucherNumber=N'" & cls00Regional.String_Filter(GetDsValue(DsTemp, "VoucherNumber")) & "' and A.SubCode='FLIN' and  B.Lock_Status='L'  ")
                If RowCount(dsDet) > 0 Then
                    MsgBox("Floor Stock In " & GetDsValue(dsDet, "RefType") & " is Locked!" & vbCrLf & "You cannot UPDATE.")
                    Exit Sub
                End If
            End If
            dsDet.Dispose()
        End If
        If pPrompt Then
            If MsgBox("Are you sure that you want to " & Chr(13) & Chr(13) & "[REVERSE STATUS] for Receipt Voucher " & GetDsValue(DsTemp, "VoucherNumber") & "?",
          vbYesNo + vbDefaultButton1) = vbNo Then Exit Sub
        End If

        cls02GL.pFAction(PCODE, "R", "RECV", pPrompt)

        DsTemp = cls00Connection.getDataSet("select * from m02recv where code=" & PCODE)

        If GetDsValue(DsTemp, "GlStatus") = "G" Then
            If pPrompt Then Call MsgBox("You CANNOT REVERSE Receipt Voucher " & GetDsValue(DsTemp, "VoucherNumber") & Chr(13) & "The status of GL is G!" & Chr(13) & Chr(13) & " You need the UN-GO GL first.", vbCritical)
            Exit Sub
        End If
        'Discount Notes (m02Jrnv) GL status checking
        If vpMod0270 = True Then
            Dim dn_sql = "SELECT A.GlStatus, A.VoucherNumber FROM m02Jrnv A INNER JOIN m02JrnvDet B ON A.VoucherNumber=B.VoucherNumber WHERE " &
                                                          "B.Sub='ARIN' And B.RefType in (SELECT VoucherNumber FROM m02Sales WHERE Source='REDC' And SourceRef='" & cls00Regional.String_Filter(GetDsValue(DsTemp, "VoucherNumber")) & "')"
            Dim ds_m02Jrnv = cls00Connection.getDataSet(dn_sql)
            If RowCount(ds_m02Jrnv) > 0 Then
                If GetDsValue(ds_m02Jrnv, "GlStatus") = "G" Then
                    If pPrompt Then Call MsgBox("You CANNOT REVERSE Journal Voucher " & GetDsValue(ds_m02Jrnv, "VoucherNumber") & Chr(13) & "The status of GL is G!" & Chr(13) & Chr(13) & " You need the UN-GO GL first.", vbCritical)
                    Exit Sub
                    ds_m02Jrnv.Clear()
                    ds_m02Jrnv.Dispose()
                End If
            End If
            ds_m02Jrnv.Clear()
            ds_m02Jrnv.Dispose()
        End If

        If GetDsValue(DsTemp, "Source") <> "" Or GetDsValue(DsTemp, "SourceRef") <> "" Or Val(GetDsValue(DsTemp, "SourceSQLID")) <> 0 Then
            If pPrompt Then Call MsgBox("You CANNOT REVERSE Receipt Voucher " & GetDsValue(DsTemp, "VoucherNumber") & Chr(13) & Chr(13) & "Please Check the SOURCE REFERENCE!" & Chr(13) & Chr(13) & "Source: " & GetDsValue(DsTemp, "Source") & "   Document No.: " & GetDsValue(DsTemp, "SourceRef"), vbCritical)
            Exit Sub
        End If

        Try
            If pHPHIHPHS_CheckTrans(GetDsValue(DsTemp, "VoucherNumber"), True) = False Then
                Exit Sub
            End If

            cls00Connection.UpdateData("UPDATE m02Recv SET URCST='R' WHERE Code = " & PCODE & "  ", vpConnStr)
            cls00Connection.UpdateData("UPDATE m02RECV SET PostStatus = 'O', LastAddEditStaff='" & vpStaffId & "', LastAddEdit = getDate() WHERE Code = " & PCODE & " ", vpConnStr)

            Dim dsDist As New DataSet
            dsDist = pRecDist(GetDsValue(DsTemp, "VoucherNumber"))
            With dsDist
                Dim i As Integer
                For i = 0 To .Tables(0).Rows.Count - 1
                    Call Update_RECV(DsTemp, dsDist, "R", i)
                Next i
            End With

            Call cls05HP.M02RECV_pCheckZWAddCharges(GetDsValue(DsTemp, "VoucherNumber"))
            Call cls05HP.M02RECV_pCheckZWTrans01(GetDsValue(DsTemp, "VoucherNumber"))

            'Get List of HP_AC
            Dim vLstHP_AC As New List(Of String)

            Dim g As Integer
            For g = 0 To dsDist.Tables(0).Rows.Count - 1
                'If SubCode is AG* then
                If Left(GetDsValue(dsDist, "SubCode", g), 2) = "AG" Then
                    'Ensure it does not already exists in the list
                    If vLstHP_AC.Contains(cls00Regional.String_Filter(GetDsValue(dsDist, "RefType", g))) = False And cls00Regional.String_Filter(GetDsValue(dsDist, "RefType", g)) <> "" Then
                        'Add to List
                        vLstHP_AC.Add(cls00Regional.String_Filter(GetDsValue(dsDist, "RefType", g)))
                    End If
                End If
                Application.DoEvents()
            Next g

            'REVERSE DISCOUNT NOTES
            If vpMod0270 = True Then
                Call m02Recv_REDC_Reverse(GetDsValue(DsTemp, "VoucherNumber"))
            End If

            'For each HP AC found in the list
            If vLstHP_AC.Count <> 0 Then
                Dim vSqlStr As String = "SELECT HP_AC,AC_STATUS FROM HPAGMAST01 WHERE 1=1 "
                Dim vSqlStrAppend As String = "AND ("
                For Each vHPAC In vLstHP_AC
                    'Execute Calculate PL
                    vSqlStrAppend = vSqlStrAppend & " HP_AC = '" & cls00Regional.String_Filter(vHPAC) & "' OR "
                Next
                If Strings.Right(vSqlStrAppend, 3) = "OR " Then vSqlStrAppend = Strings.Left(vSqlStrAppend, vSqlStrAppend.Length - 3)
                vSqlStrAppend = vSqlStrAppend & ")"

                'Get Dataset of HP_AC with AC_STATUS
                Dim vDsHPACStatus As DataSet = cls00Connection.getDataSetZW(vSqlStr & vSqlStrAppend)
                Dim x As Integer
                If vDsHPACStatus.Tables(0).Rows.Count > 0 Then
                    For x = 0 To vDsHPACStatus.Tables(0).Rows.Count - 1
                        cls05HAG.pCheckPayvRecvAutoClose(cls00Regional.String_Filter(GetDsValue(vDsHPACStatus, "HP_AC", x)))
                    Next x
                End If
                vDsHPACStatus.Clear()
                vDsHPACStatus.Dispose()
                vLstHP_AC.Clear()
            End If
            'Save the Action to Event Log
            If vppSysEventLog = "Y" Then
                Call cls07Maintain.EventLog_Insert(vpStaffId, "RECV", GetDsValue(DsTemp, "VoucherNumber"), "REVERSE", Now, GetDsValue(DsTemp, "ChequeAmount"), GetDsValue(DsTemp, "BaseAmount"), 0, GetDsValue(DsTemp, "CustomerCode"), "", PCODE)
            End If

            dsDist.Clear()
            dsDist.Dispose()
            DsTemp.Clear()
            dsDist.Dispose()

            cls00Connection.UpdateData("UPDATE m02Recv SET URCST='C' WHERE Code = " & PCODE & "  ", vpConnStr)
            pResult = True
        Catch ex As Exception
            Throw ex
        End Try
ExitFunction:
    End Sub

    Public Function Vehicle_LockStatusCheck(ByVal pVoucherNumber As String) As Boolean
        Try
            Vehicle_LockStatusCheck = Vehicle_LockStatusCheck(pVoucherNumber, True)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function Vehicle_LockStatusCheck(ByVal pVoucherNumber As String, ByVal pPrompt As Boolean) As Boolean
        Try
            Vehicle_LockStatusCheck = False
            Dim vRsTemp As New DataSet
            vRsTemp = cls00Connection.getDataSet("SELECT RefType,CostCode FROM m02RecvDet " &
                    "WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' " &
                    "AND (SubCode = 'HPHI' OR SubCode = 'HPHS') ")
            With vRsTemp
                For i = 0 To RowCount(vRsTemp) - 1
                    'If cls05HP.VHP01_HPMAST01_LockStatusCheck(GetDsValue(vRsTemp, "RefType", i), pVoucherNumber) = False Then Exit Function
                    If HpLcSt_SingleCheck(GetDsValue(vRsTemp, "RefType", i), pPrompt) = False Then Exit Function
                Next i
            End With
            Vehicle_LockStatusCheck = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function HpLcSt_SingleCheck(ByVal HpAcct As String) As Boolean
        Try
            HpLcSt_SingleCheck = HpLcSt_SingleCheck(HpAcct, True)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function HpLcSt_SingleCheck(ByVal HpAcct As String, ByVal pPrompt As Boolean) As Boolean
        Try
            Dim LSreg_rev As String = ""
            HpLcSt_SingleCheck = False
            If cls05HP.VHP01_HPMAST01_LockCollectionStatusCheck(HpAcct) = True Then
                If pPrompt Then
                    MsgBox("The Hp Acct  " & HpAcct & " is Lock Collection !", vbCritical)
                End If
                Exit Function
            End If
            HpLcSt_SingleCheck = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function Vehicle_UpdateCheck(ByVal pVoucherNumber As String) As Boolean
        Try
            Vehicle_UpdateCheck = Vehicle_UpdateCheck(pVoucherNumber, True)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function Vehicle_UpdateCheck(ByVal pVoucherNumber As String, ByVal pPrompt As Boolean) As Boolean
        Try
            Vehicle_UpdateCheck = False
            Dim vRsTemp As New DataSet
            vRsTemp = cls00Connection.getDataSet("SELECT RefType,CostCode FROM m02RecvDet " &
                    "WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' " &
                    "AND (SubCode = 'HPHI' OR SubCode = 'HPHS') ")
            With vRsTemp
                For i = 0 To RowCount(vRsTemp) - 1
                    If Vehicle_SingleCheck(GetDsValue(vRsTemp, "RefType", i), GetDsValue(vRsTemp, "CostCode", i), pPrompt) = False Then Exit Function
                Next i
            End With
            Vehicle_UpdateCheck = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function Vehicle_SingleCheck(ByVal HpAcct As String, ByVal Reg_Rev As String) As Boolean
        Try
            Vehicle_SingleCheck = Vehicle_SingleCheck(HpAcct, Reg_Rev, True)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function Vehicle_SingleCheck(ByVal HpAcct As String, ByVal Reg_Rev As String, ByVal pPrompt As Boolean) As Boolean
        Try
            Dim LSreg_rev As String = ""
            Vehicle_SingleCheck = False
            If cls05HP.VHP01_HPMAST01_HPAC_Exist(HpAcct, LSreg_rev) = False Then
                If pPrompt Then
                    MsgBox("The RECEIPT has invalid Hp Acct  " & HpAcct & "!", vbCritical)
                End If
                Exit Function
            End If
            Vehicle_SingleCheck = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function pRecDist(ByVal vVoucherNumber As String) As DataSet ' To retrieve data from database to display in environment screen
        pRecDist = Nothing
        Dim strSqlDist As String
        Dim ds02RecvDist As New DataSet
        Try
            strSqlDist = "SELECT IsNull(EarlyPaymentDiscount,0) As EarlyPaymentDiscount,* FROM m02RecvDet WHERE VoucherNumber = '" & vVoucherNumber & "' ORDER BY SubCode, Sequence "
            ds02RecvDist = cls00Connection.getDataSet(strSqlDist, vpConnStr)
            pRecDist = ds02RecvDist
        Catch ex As Exception
            MsgBox("<f02Recv.pRecDist> " & ex.Message)
        End Try
    End Function


    Private Function pRecDist_ForDiscountNote(ByVal vVoucherNumber As String) As DataSet
        pRecDist_ForDiscountNote = Nothing
        Dim strSqlDist As String
        Dim ds02RecvDist As New DataSet
        Try
            strSqlDist = "SELECT IsNull(EarlyPaymentDiscount,0) As EarlyPaymentDiscount,* FROM m02RecvDet WHERE VoucherNumber = '" & vVoucherNumber & "' AND IsNull(EarlyPaymentDiscount,0)=1 AND SubCode='ARIN' ORDER BY Sequence "
            ds02RecvDist = cls00Connection.getDataSet(strSqlDist, vpConnStr)
            pRecDist_ForDiscountNote = ds02RecvDist
        Catch ex As Exception
            MsgBox("<f02Recv.pRecDist_ForDiscountNote> " & ex.Message)
        End Try
    End Function

    ''Old Reference 
    'Public Sub pUpdateFAction(ByVal pcode As String)
    '    If vppRecvUpdateFAction Like "*GOGL*" Then Call m02Recv_GOGL(pcode, True)
    '    If vppRecvUpdateFAction Like "*BANK*" Then Call m02Recv_BankIn(pcode, True)
    'End Sub

    'Private Sub pReverseFAction(ByVal Pcode As String)
    '    If vppRecvReverseFAction Like "*UNGL*" Then Call m02Recv_UNGLGO(Pcode, True)
    '    If vppRecvReverseFAction Like "*BANK*" Then Call m02Recv_BankOut(Pcode, True)
    'End Sub

    Public Sub m02Recv_GOGL(ByVal PCODE As String, Optional ByVal pNoPrompt As Boolean = False)
        Dim DsTemp As New DataSet
        DsTemp = cls00Connection.getDataSet("select * from m02recv where code=" & PCODE)
        If RowCount(DsTemp) <= 0 Then Exit Sub

        Dim strVoucherNumber As String = GetDsValue(DsTemp, "vouchernumber")
        Dim strErrorCode As String = ""
        Try
            'Normal Checking

            If cls02GL.GLCheck(strVoucherNumber, "RECV", strErrorCode) = False Then
                If Not pNoPrompt Then MsgBox("You CANNOT GO GL for this one!" & vbCrLf & cls02GL.UpdateCheckError(strErrorCode), vbCritical)
                Exit Sub
            End If

            'GST Check
            If vppLedgerGstOutput = "" And vppGstRegNos <> "" Then
                If Not pNoPrompt Then Call MsgBox("PARAMETER 'GST OUTPUT' NOT PROPERLY SETUP!", vbCritical)
                Exit Sub
            End If
            Dim dsDet As DataSet = cls00Connection.getDataSet("select * from m02RecvDet where VoucherNumber='" & cls00Regional.String_Filter(strVoucherNumber) & "'")
            If RowCount(dsDet) > 0 Then
                For i = 0 To RowCount(dsDet) - 1
                    If GetDsValue(dsDet, "SubCode", i) = "HPHI" Or GetDsValue(dsDet, "SubCode", i) = "HPHS" Then
                        If vppLedgerZhpAddChrg = "" Or cls02GL.LedgerCode_Exist(vppLedgerZhpAddChrg, "") = False Then
                            If Not pNoPrompt Then MsgBox("System Parameter for LEDGER_ZHP_ADD_CHARGE did not set properly")
                            cls00Connection.UpdateData("update m02Recv set GE='SP' where code=" & PCODE)
                            Exit Sub
                        End If
                    End If
                Next
            End If

            If GetDsValue(DsTemp, "GlStatus") = "O" Then
                'Period Check
                If cls00Regional.Period_Current(GetDsValue(DsTemp, "GlPeriod"), False) = False Then
                    If Not pNoPrompt Then Call MsgBox("You CANNOT GO GL for Receipt Voucher " & strVoucherNumber & Chr(13) & Chr(13) & "Receipt GL Period Year is " & Strings.Left(GetDsValue(DsTemp, "GlPeriod"), 4) & Chr(13) & Chr(13) & "System  GL Period Year is " & vppPeriodCurYear, vbCritical)
                    Exit Sub
                End If

                'Status Check
                If GetDsValue(DsTemp, "poststatus") = "O" Then
                    If Not pNoPrompt Then Call MsgBox("You CANNOT GO GL for Receipt Voucher " & strVoucherNumber & Chr(13) & Chr(13) & "The Status is OPEN!" & Chr(13) & Chr(13) & "You need to UPDATE the voucher first.", vbCritical)
                    Exit Sub
                End If

                If GetDsValue(DsTemp, "poststatus") = "H" Then
                    If Not pNoPrompt Then Call MsgBox("You CANNOT GO GL for Receipt Voucher " & strVoucherNumber & Chr(13) & Chr(13) & "The Status is HOLD!" & Chr(13) & Chr(13) & "You need to CHANGE STATUS first.", vbCritical)
                    Exit Sub
                End If

                If GetDsValue(DsTemp, "poststatus") = "V" Then
                    If Not pNoPrompt Then Call MsgBox("You CANNOT GO GL for Receipt Voucher " & strVoucherNumber & Chr(13) & Chr(13) & "The status is VOID!" & Chr(13) & Chr(13) & "You need to CHANGE STATUS first.", vbCritical)
                    Exit Sub
                End If

                'Prompt for Yes / No
                If Not pNoPrompt Then
                    If MsgBox("Are you sure that you want to " & Chr(13) & Chr(13) & "[GO GL] for Receipt Voucher " & strVoucherNumber & "?", vbYesNo + vbDefaultButton1) = vbNo Then
                        Exit Sub
                    End If
                End If

                If cls00Common.pGetFiledValue("m02Recv", "GLStatus", "Code", Val(GetDsValue(DsTemp, "Code")), vpConnStr).Equals("R") Then
                    If Not pNoPrompt Then
                        MsgBox("[GO GL] running by another user for " & strVoucherNumber & Chr(13) & Chr(13))
                    End If
                    Exit Sub
                ElseIf cls00Common.pGetFiledValue("m02Recv", "GLStatus", "Code", Val(GetDsValue(DsTemp, "Code")), vpConnStr).Equals("G") Then
                    Exit Sub
                Else
                    cls00Connection.UpdateData("UPDATE m02Recv SET GlStatus = 'R' WHERE Code = " & PCODE & "  ", vpConnStr) '[sen] 20131120 ST201311-000097
                End If

                Call cls02GL.GlTrans_Common(strVoucherNumber, "RECV", "G")
                Dim sqlStr As String = "select sum(DebitBaseAmt) as TotalDebit,sum(CreditBaseAmt) as TotalCredit
                                        from (SELECT case when T.CreditBase <0 then -T.CreditBase when T.DebitBase <0 THEN 0 else T.DebitBase end as 
                                        DebitBaseAmt ,case when T.DebitBase <0 then -T.DebitBase when T.CreditBase <0 THEN 0 else T.CreditBase end as
                                        CreditBaseAmt FROM m02GlTransaction as T, m02ChartOfAccounts as C Where C.LedgerCode = T.LedgerCode AND
                                        C.SubLedgerCode = T.SubLedgerCode  and  isnull(C.InternalBranch,'') = isnull(T.InternalBranch,'')
                                        AND T.TransReference = N'" & cls00Regional.String_Filter(strVoucherNumber) & "' AND T.Sub =  'RECV') AS tab1"
                Dim dsGL As DataSet = cls00Connection.getDataSet(sqlStr)
                If RowCount(dsGL) > 0 Then
                    If Val(GetDsValue(dsGL, "TotalDebit")) <> Val(GetDsValue(dsGL, "TotalCredit")) Then
                        cls00Connection.UpdateData("update m02Recv set GE='OB' where code=" & PCODE)
                        Call cls02GL.GlTrans_Common(strVoucherNumber, "RECV", "O")
                    End If
                End If
                dsGL.Dispose()

                If vppSysEventLog = "Y" Then
                    Call cls07Maintain.EventLog_Insert(vpStaffId, "RECV", GetDsValue(DsTemp, "VoucherNumber"), "GOGL", Now, Val(GetDsValue(DsTemp, "ChequeAmount")), Val(GetDsValue(DsTemp, "BaseAmount")), 0, GetDsValue(DsTemp, "CustomerCode"), "", PCODE)
                End If
            End If
            DsTemp.Clear()
            DsTemp.Dispose()
        Catch ex As Exception
            Throw ex
        Finally
            cls00Connection.UpdateData("UPDATE m02Recv SET GlStatus = 'O' WHERE Code = " & PCODE & " And GLStatus='R'  ", vpConnStr)
        End Try
    End Sub

    Public Sub m02Recv_UNGLGO(ByVal PCODE As String, Optional ByVal pNoPrompt As Boolean = False)
        Dim DsTemp As New DataSet
        DsTemp = cls00Connection.getDataSet("select * from m02recv where code=" & PCODE)
        If RowCount(DsTemp) <= 0 Then Exit Sub
        Try
            Dim strVoucherNumber As String
            strVoucherNumber = GetDsValue(DsTemp, "Vouchernumber")

            If vppLedgerGstOutput = "" And vppGstRegNos <> "" Then
                If Not pNoPrompt Then Call MsgBox("PARAMETER 'GST OUTPUT' NOT PROPERLY SETUP!", vbCritical)
                Exit Sub
            End If

            If GetDsValue(DsTemp, "GlStatus") = "G" Then
                If cls00Regional.Period_Current(GetDsValue(DsTemp, "GlPeriod"), False) = False Then
                    If Not pNoPrompt Then Call MsgBox("You CANNOT UN-GO GL for Receipt Voucher " & strVoucherNumber & Chr(13) & Chr(13) & "Receipt GL Period Year is " & Strings.Left(GetDsValue(DsTemp, "GlPeriod"), 4) & Chr(13) & Chr(13) & "System  GL Period Year is " & vppPeriodCurYear, vbCritical)
                    Exit Sub
                End If

                If vppGoGLForBank Then
                    If GetDsValue(DsTemp, "BankStatus").ToUpper <> "O" And GetDsValue(DsTemp, "BankStatus").Trim <> "" Then
                        MsgBox("UnBank 1st!")
                        Exit Sub
                    End If
                End If

                If Not pNoPrompt Then
                    If MsgBox("Are you sure that you want to " & Chr(13) & Chr(13) & "[UN-GO GL] for Receipt Voucher " & strVoucherNumber & "?", vbYesNo + vbDefaultButton1) = vbNo Then
                        Exit Sub
                    End If
                End If

                Call cls02GL.GlTrans_Common(strVoucherNumber, "RECV", "O")

                cls00Connection.UpdateData("UPDATE m02Recv SET LastAddEditStaff='" & vpStaffId & "', LastAddEdit = getDate() WHERE Code = " & PCODE & "  ", vpConnStr) '[sen] 20131120 ST201311-000097

                'Save the Action to Event Log
                If vppSysEventLog = "Y" Then
                    Call cls07Maintain.EventLog_Insert(vpStaffId, "RECV", GetDsValue(DsTemp, "VoucherNumber"), "UNGO", Now, Val(GetDsValue(DsTemp, "ChequeAmount")), Val(GetDsValue(DsTemp, "BaseAmount")), 0, GetDsValue(DsTemp, "CustomerCode"), "", PCODE)
                End If
            End If
            DsTemp.Clear()
            DsTemp.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub m02Recv_BankIn(ByVal pcode As String, Optional ByVal pNoPrompt As Boolean = False)
        Dim DsTemp As New DataSet
        DsTemp = cls00Connection.getDataSet("Select * from m02recv where code=" & pcode)
        If RowCount(DsTemp) <= 0 Then Exit Sub

        Try
            If cls00Regional.Period_RVBANKLOCK(GetDsValue(DsTemp, "CalendarPeriod")) = "Y" Then
                If pNoPrompt = False Then MsgBox("This Calendar Period is LOCKED!", vbCritical)
                vpError = True
                Exit Sub
            End If
            If GetDsValue(DsTemp, "BankStatus") <> "O" Then Exit Sub

            If GetDsValue(DsTemp, "poststatus") = "V" Then
                If Not pNoPrompt Then Call MsgBox("You CANNOT BANK for Receipt Voucher " & GetDsValue(DsTemp, "VoucherNumber") & Chr(13) & Chr(13) & "The status is VOID!" & Chr(13) & Chr(13) & "You need to CHANGE STATUS first.", vbCritical)
                Exit Sub
            End If

            If vppGoGLForBank Then
                If GetDsValue(DsTemp, "GlStatus").ToUpper <> "G" Then
                    MsgBox("Please Go-GL first!")
                    Exit Sub
                End If
            End If

            If GetDsValue(DsTemp, "BATCHNO").Equals(String.Empty) Then
                If cls00Regional.Number_Dbl(Val(GetDsValue(DsTemp, "BankAmount"))) = 0 Then
                    If Not pNoPrompt Then Call MsgBox("The bank amount is ZERO!", vbCritical)
                    Exit Sub
                End If
            Else
                Using dsInvalid As DataSet = cls00Connection.getDataSet("SELECT 1 FROM m02Recv WHERE BankAmount=0 AND BATCHNO='" & cls00Regional.String_Filter(GetDsValue(DsTemp, "BATCHNO")) & "'")
                    If RowCount(dsInvalid) > 0 Then
                        If Not pNoPrompt Then Call MsgBox("Some bank amount with " & GetDsValue(DsTemp, "BATCHNO") & " is ZERO!", vbCritical)
                        Exit Sub
                    End If
                End Using
            End If


            If m02Recv_BankStatus(GetDsValue(DsTemp, "VoucherNumber")) = "B" Then
                If Not pNoPrompt Then MsgBox("The receipt is BANK already. ", vbCritical)
                Exit Sub
            End If

            If Not pNoPrompt Then
                If MsgBox("Are you sure that you want to " & Chr(13) & Chr(13) & "[ BANK ] " & GetDsValue(DsTemp, "ChequeCurrency") & " " & Val(GetDsValue(DsTemp, "ChequeAmount")) & " to " & GetDsValue(DsTemp, "Bankid") & Chr(13) & Chr(13) & "For Receipt Voucher " & GetDsValue(DsTemp, "VoucherNumber") & "?", vbYesNo + vbDefaultButton1) = vbNo Then
                    Exit Sub
                End If
            End If

            Call pBankTrans("B", GetDsValue(DsTemp, "VoucherNumber"), pNoPrompt)

            'Save the Action to Event Log
            If vppSysEventLog = "Y" Then
                Call cls07Maintain.EventLog_Insert(vpStaffId, "RECV", GetDsValue(DsTemp, "VoucherNumber"), "BANKIN", Now, GetDsValue(DsTemp, "ChequeAmount"), GetDsValue(DsTemp, "BaseAmount"), 0, GetDsValue(DsTemp, "CustomerCode"), "", pcode)
            End If
            DsTemp.Clear()
            DsTemp.Dispose()

        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub m02Recv_BankOut(ByVal pcode As String, Optional ByVal pNoPrompt As Boolean = False)
        Dim DsTemp As New DataSet
        DsTemp = cls00Connection.getDataSet("select * from m02recv where code=" & pcode)
        If RowCount(DsTemp) <= 0 Then Exit Sub
        Try
            If GetDsValue(DsTemp, "BankStatus") <> "B" Then Exit Sub
            If vppGoGLForBank Then
                If GetDsValue(DsTemp, "GlStatus").ToUpper <> "G" Then
                    MsgBox("Please Go-GL first!")
                    Exit Sub
                End If
            End If
            If cls00Regional.Period_RVBANKLOCK(GetDsValue(DsTemp, "CalendarPeriod")) = "Y" Then
                If pNoPrompt = False Then MsgBox("This Calendar Period is LOCKED!", vbCritical)
                vpError = True
                Exit Sub
            End If
            If Not pNoPrompt Then
                If MsgBox("Are you sure that you want to " & Chr(13) & Chr(13) & "[BANK REVERSE] " & GetDsValue(DsTemp, "ChequeCurrency") & " " & Val(GetDsValue(DsTemp, "ChequeAmount")) & " from " & GetDsValue(DsTemp, "Bankid") & Chr(13) & Chr(13) & "For Receipt Voucher " & GetDsValue(DsTemp, "VoucherNumber") & "?", vbYesNo + vbDefaultButton1) = vbNo Then Exit Sub
            End If

            If m02Recv_BankStatus(GetDsValue(DsTemp, "VoucherNumber")) <> "B" Then
                If Not pNoPrompt Then MsgBox("The Receipt has been [BANK REVERSE]. Please Refresh the Data!", vbCritical)
                Exit Sub
            End If

            Call pBankTrans("R", GetDsValue(DsTemp, "VoucherNumber"), pNoPrompt)
            If vppDelBankTranUnBank Then
                If GetDsValue(DsTemp, "BankId").Trim <> "" Then
                    cls00Connection.UpdateData("delete  from m02BankTransaction  where Module ='RECV' and Reference =N'" & cls00Regional.String_Filter(GetDsValue(DsTemp, "VoucherNumber")) & "' and BankId =N'" & cls00Regional.String_Filter(GetDsValue(DsTemp, "BankId")) & "'")
                    If GetDsValue(DsTemp, "BATCHNO") <> "" Then
                        cls00Connection.UpdateData("delete  from m02BankTransaction  where Module ='RECV' and Reference =N'BATCHNO:" & cls00Regional.String_Filter(GetDsValue(DsTemp, "BATCHNO")) & "' and BankId =N'" & cls00Regional.String_Filter(GetDsValue(DsTemp, "BankId")) & "'")
                    End If
                End If
            End If
            'Save the Action to Event Log
            If vppSysEventLog = "Y" Then
                Call cls07Maintain.EventLog_Insert(vpStaffId, "RECV", GetDsValue(DsTemp, "VoucherNumber"), "BANKOUT", Now, GetDsValue(DsTemp, "ChequeAmount"), GetDsValue(DsTemp, "BaseAmount"), 0, GetDsValue(DsTemp, "CustomerCode"), "", pcode)
            End If
            DsTemp.Clear()
            DsTemp.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub pBankTrans(ByVal vAction As String, ByVal vVoucherNumber As String, Optional ByVal pNoPrompt As Boolean = False)
        Try
            Dim strVoucherNumber As String = vVoucherNumber
            Dim rs02Recv As New DataSet

            rs02Recv = cls00Connection.getDataSet("SELECT *  FROM m02Recv WHERE VoucherNumber='" & cls00Regional.String_Filter(strVoucherNumber) & "'", vpConnStr)
            If rs02Recv.Tables(0).Rows.Count <> 1 Then Exit Sub
            Dim vFinakBank As String = ""

            If GetDsValue(rs02Recv, "BATCHNO") <> "" Then
                Dim DsBatch As New DataSet
                Select Case vAction
                    Case "B"
                        DsBatch = cls00Connection.getDataSet("select sum(isnull(ChequeAmount,0)) as TtlChequeAmount , sum(isnull(BankAmount,0)) as TtlBankAmount , sum(isnull(BaseAmount,0)) as TtlBaseAmount from m02Recv WHERE (BankStatus='O' OR BankStatus='') AND PostStatus <> 'V' and BATCHNO='" & GetDsValue(rs02Recv, "BATCHNO") & "' and bankid='" & GetDsValue(rs02Recv, "bankid") & "' and CalendarPeriod='" & GetDsValue(rs02Recv, "CalendarPeriod") & "' ")
                    Case "R"
                        DsBatch = cls00Connection.getDataSet("select sum(isnull(ChequeAmount,0)) as TtlChequeAmount , sum(isnull(BankAmount,0)) as TtlBankAmount , sum(isnull(BaseAmount,0)) as TtlBaseAmount from m02Recv WHERE BankStatus='B' AND PostStatus <> 'V' and BATCHNO='" & GetDsValue(rs02Recv, "BATCHNO") & "' and bankid='" & GetDsValue(rs02Recv, "bankid") & "' and CalendarPeriod='" & GetDsValue(rs02Recv, "CalendarPeriod") & "' ")
                End Select
                With rs02Recv.Tables(0).Rows(0)
                    If cls02bank.Bank_Transaction(!BankID.ToString, vAction, "RECV", !CalendarPeriod.ToString, !GlPeriod.ToString, FormatDateTime(Date.Today), "BATCHNO:" & GetDsValue(rs02Recv, "BATCHNO"), "BATCH RECEIPT", "BATCH RECEIPT", !ChequeCurrency.ToString, Val(GetDsValue(DsBatch, "TtlChequeAmount")), Val(GetDsValue(DsBatch, "TtlBankAmount")), Val(GetDsValue(DsBatch, "TtlBaseAmount")), "BATCH RECEIPT", Not vpSec0206BankDate, pNoPrompt, !ReceiptDate.ToString, GetDsValue(rs02Recv, "BATCHNO"), vFinakBank) = True Then
                        If cls00Connection.UpdateData("UPDATE m02Recv SET BankStatus = '" & IIf(vAction = "B", "B", "O") & "' , BankDate = CONVERT(DATETIME,'" & vpBankDateReturn & "',103)  " & IIf(vFinakBank <> "", ", bankid='" & cls00Regional.String_Filter(vFinakBank) & "' ", " ") & "  WHERE BATCHNO='" & GetDsValue(rs02Recv, "BATCHNO") & "' AND PostStatus <> 'V' and bankid='" & GetDsValue(rs02Recv, "bankid") & "' and CalendarPeriod='" & GetDsValue(rs02Recv, "CalendarPeriod") & "' ", vpConnStr) = False Then MsgBox("Update Status Error!")
                        If cls00Connection.UpdateData("UPDATE m02Recv SET  LastAddEditStaff='" & vpStaffId & "', LastAddEdit = getDate() WHERE BATCHNO='" & GetDsValue(rs02Recv, "BATCHNO") & "' AND PostStatus <> 'V' and bankid='" & GetDsValue(rs02Recv, "bankid") & "' and CalendarPeriod='" & GetDsValue(rs02Recv, "CalendarPeriod") & "' ", vpConnStr) = False Then MsgBox("Update Status Error!")
                    End If
                End With
            Else
                With rs02Recv.Tables(0).Rows(0)
                    If cls02bank.Bank_Transaction(!BankID.ToString, vAction, "RECV", !CalendarPeriod.ToString, !GlPeriod.ToString, FormatDateTime(Date.Today), !VoucherNumber.ToString, !Cheque.ToString, !ReceiptFrom.ToString, !ChequeCurrency.ToString, Val(!ChequeAmount.ToString), Val(!BankAmount.ToString), Val(!BaseAmount.ToString), Strings.Left(!Comments.ToString, 40), Not vpSec0206BankDate, pNoPrompt, !ReceiptDate.ToString, "", vFinakBank) = True Then
                        If cls00Connection.UpdateData("UPDATE m02Recv SET BankStatus = '" & IIf(vAction = "B", "B", "O") & "' , BankDate = CONVERT(DATETIME,'" & vpBankDateReturn & "',103) " & IIf(vFinakBank <> "", ", bankid='" & cls00Regional.String_Filter(vFinakBank) & "' ", " ") & " WHERE VoucherNumber = '" & cls00Regional.String_Filter(strVoucherNumber) & "' ", vpConnStr) = False Then MsgBox("Update Status Error!")
                        If cls00Connection.UpdateData("UPDATE m02Recv SET  LastAddEditStaff='" & vpStaffId & "', LastAddEdit = getDate()  WHERE VoucherNumber = '" & cls00Regional.String_Filter(strVoucherNumber) & "' ", vpConnStr) = False Then MsgBox("Update Status Error!")
                    End If
                End With
            End If

            rs02Recv.Clear()
            rs02Recv.Dispose()

        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Private Function m02Recv_pGenerateInvoiceHeader(ByVal pVoucherNumber As String, ByVal pSalesDataSet As DataSet, ByVal pRecvDataSet As DataSet, ByVal pRecvHeaderCode As Decimal, ByVal pCode As Decimal) As Boolean
        Using dsRefMon = cls00Connection.getDataSet("select * from m02refmonitor where reftype =(select DiscRefMonitorAR from m02AccSetup)")
            Dim gst As String = "", gstRate As Double = 0
            Dim dsTmp = cls00Connection.getDataSet("Select SalesGst from m03" & GetDsValue(pSalesDataSet, "ContactType") & " where id='" & GetDsValue(pSalesDataSet, "CustCode") & "' ")
            If RowCount(dsTmp) > 0 Then
                gst = GetDsValue(dsTmp, "SalesGst")
                gstRate = cls00GST.Gst_Rate(gst)
            ElseIf RowCount(dsRefMon) > 0 Then
                gst = GetDsValue(dsRefMon, "GST")
                gstRate = GetDsValue(dsRefMon, "GSTRate")
            Else
                gst = GetDsValue(pSalesDataSet, "GST")
                gstRate = GetDsValue(pSalesDataSet, "GSTRate")
            End If

            Return cls02Sales.pSalesHeader_InsertRecords_ForDiscountNotes(pVoucherNumber, GetDsValue(pRecvDataSet, "CalendarPeriod"), "ARDC", vppSlsInvDefPrefix, CDate(GetDsValue(pRecvDataSet, "ReceiptDate")),
                                                     IIf(IsDate(GetDsValue(pSalesDataSet, "DueDate")), GetDsValue(pSalesDataSet, "DueDate"), GetDsValue(pSalesDataSet, "SalesDate")), GetDsValue(pSalesDataSet, "ContactType"), GetDsValue(pSalesDataSet, "CustCode"),
                                                    GetDsValue(pSalesDataSet, "CustName"), GetDsValue(pSalesDataSet, "Terms"), GetDsValue(pSalesDataSet, "TermsDay"),
                                                    GetDsValue(pSalesDataSet, "CustBranchCode"), GetDsValue(pSalesDataSet, "CustAttention"), GetDsValue(pSalesDataSet, "ReferenceYour"),
                                                    GetDsValue(pSalesDataSet, "ReferenceOur"), GetDsValue(pSalesDataSet, "PoNo"), GetDsValue(pSalesDataSet, "Currency"), 1, GetDsValue(pSalesDataSet, "CustContactCode"),
                                                    "Early Payment Discount for " & GetDsValue(pSalesDataSet, "VoucherNumber") & "", GetDsValue(pSalesDataSet, "StaffCode"), GetDsValue(pSalesDataSet, "SupportCode"), GetDsValue(pSalesDataSet, "ProspectID"),
                                                    GetDsValue(pSalesDataSet, "Project"), GetDsValue(pSalesDataSet, "LedgerCode"), GetDsValue(pSalesDataSet, "SubLedgerCode"), gst,
                                                    gstRate, GetDsValue(pSalesDataSet, "SequenceJump"),
                                                    GetDsValue(pSalesDataSet, "ValueOriginal"), GetDsValue(pSalesDataSet, "ValueBase"), GetDsValue(pSalesDataSet, "GstOriginal"), GetDsValue(pSalesDataSet, "GstBase"),
                                                    GetDsValue(pSalesDataSet, "AppliedOriginal"), GetDsValue(pSalesDataSet, "AppliedBase"), GetDsValue(pSalesDataSet, "ReceiptOriginal"), GetDsValue(pSalesDataSet, "ReceiptBase"),
                                                    GetDsValue(pSalesDataSet, "CreditOriginal"), GetDsValue(pSalesDataSet, "CreditBase"), GetDsValue(pSalesDataSet, "BalanceOriginal"), GetDsValue(pSalesDataSet, "BalanceBase"),
                                                    GetDsValue(pSalesDataSet, "LedgerName"), vpStaffId, Now.Date, GetDsValue(pSalesDataSet, "GLPeriod"), "O", GetDsValue(pSalesDataSet, "SalesGrp"), GetDsValue(pSalesDataSet, "CompanyGroup"),
                                                    GetDsValue(pSalesDataSet, "LocateGrp"), True, GetDsValue(pSalesDataSet, "SystemPrefix"), GetDsValue(pSalesDataSet, "Purpose"),
                                                    GetDsValue(pSalesDataSet, "Department"), GetDsValue(pSalesDataSet, "PaidOriginal"), GetDsValue(pSalesDataSet, "PaidBase"), GetDsValue(pSalesDataSet, "SequenceMax"),
                                                    GetDsValue(pSalesDataSet, "AutoPost"), GetDsValue(pSalesDataSet, "VehNo"), GetDsValue(pSalesDataSet, "Dealer"), GetDsValue(pSalesDataSet, "Driver"),
                                                    "Y", GetDsValue(pSalesDataSet, "CustAddBlock"), GetDsValue(pSalesDataSet, "CustAddNos"), GetDsValue(pSalesDataSet, "CustAddFloor"), GetDsValue(pSalesDataSet, "CustAddUnit"),
                                                    GetDsValue(pSalesDataSet, "CustAddBuilding"), GetDsValue(pSalesDataSet, "CustAddress1"), GetDsValue(pSalesDataSet, "CustAddStreet"), GetDsValue(pSalesDataSet, "CustAddPostal"),
                                                    GetDsValue(pSalesDataSet, "CustAddState"), GetDsValue(pSalesDataSet, "CustAddCity"), GetDsValue(pSalesDataSet, "CustAddCountry"), GetDsValue(pSalesDataSet, "CustTelephone"), GetDsValue(pSalesDataSet, "DeliveryAddress1"),
                                                    GetDsValue(pSalesDataSet, "DeliveryAddress2"), GetDsValue(pSalesDataSet, "CustFax"), GetDsValue(pSalesDataSet, "PrintCounter"), "REDC", GetDsValue(pRecvDataSet, "VoucherNumber"),
                                                    Val(pRecvHeaderCode), GetDsValue(pSalesDataSet, "Location"), pCode)
        End Using
    End Function

    Private Sub m02Recv_GenerateDiscountNotes(ByVal dsDist As DataSet, DsTemp As DataSet)
        Try
            Dim dsSalesForHeaderGenerate As DataSet = cls00Connection.getDataSet("SELECT * FROM m02Sales WHERE VoucherNumber='" & GetDsValue(dsDist, "RefType") & "' ")

            Dim vSalesHeaderCode As Integer = cls02Sales.InitSqlCode("m02Sales", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
            Dim VoucherNumber As String = ""
            Dim Prefix As String = vppSlsInvDiscNotesPrefix
            VoucherNumber = cls00DocControl.DocControl_Add(Prefix, vppDocWidthArin, GetDsValue(DsTemp, "CalendarPeriod"))
            If m02Recv_pGenerateInvoiceHeader(VoucherNumber, dsSalesForHeaderGenerate, DsTemp, Val(GetDsValue(DsTemp, "Code")), vSalesHeaderCode) = False Then
                MsgBox("Insert Sales Header Error!")
                cls00Connection.UpdateData("DELETE FROM M02SALES WHERE CODE=" & vSalesHeaderCode)
                Exit Sub
            End If

            Dim CommentsForJrnv As String = ""

            Dim JrnvVoucherNumber As String = cls02Jrnv.pGenerateJrnvHeader_DiscountNotes(CommentsForJrnv, DsTemp)

            For i = 0 To RowCount(dsDist) - 1
                Dim dsSales As DataSet = cls00Connection.getDataSet("SELECT * FROM m02Sales WHERE VoucherNumber='" & GetDsValue(dsDist, "RefType", i) & "' ")
                Dim dsRefMon As DataSet = cls00Connection.getDataSet("SELECT A.*, B.LedgerName FROM m02RefMonitor A LEFT OUTER JOIN m02ChartOfAccounts B ON A.LedgerCode = B.LedgerCode AND A.SubLedgerCode = B.SubLedgerCode WHERE 1=1 And RefType='" & cls00Regional.String_Filter(vppDiscNotesRefType) & "'")
                Dim dsDefLedger As DataSet = cls00Connection.getDataSet("select GstType,Ledger,SubLedger from m03CompanyDefaultLedger where CompanyID='" & GetDsValue(dsSales, "CustCode") & "' And Module='ARDC' AND SubCode='DIST'")
                Dim dsComp As DataSet = cls00Connection.getDataSet("Select SalesGst from m03Company where ID='" & GetDsValue(dsSales, "CustCode") & "' ")

                Dim DefLedgerExist = IIf(RowCount(dsDefLedger) <= 0, False, True)
                Dim CreditAmount As Decimal = 0

                Dim StrGst = IIf(DefLedgerExist, GetDsValue(dsDefLedger, "GSTType"), GetDsValue(dsRefMon, "GST"))
                If RowCount(dsComp) > 0 Then
                    If GetDsValue(dsComp, "Salesgst") <> "" Then
                        StrGst = GetDsValue(dsComp, "Salesgst")
                    End If
                End If

                If Format2Value(GetDsValue(dsDist, "DiscAllowAmt")) <> 0 Then
                    Dim vSalesDetCode As Integer = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
                    If cls02Sales.pSalesDetails_InsertRecords_ForDiscountNote(VoucherNumber, "", "DIST", IIf(DefLedgerExist, GetDsValue(dsDefLedger, "Ledger"), GetDsValue(dsRefMon, "LedgerCode")), IIf(DefLedgerExist, GetDsValue(dsDefLedger, "SubLedger"), GetDsValue(dsRefMon, "SubLedgerCode")), "", vppDiscNotesRefType, StrGst,
                                                            IIf(DefLedgerExist, cls00GST.Gst_Rate(GetDsValue(dsDefLedger, "GSTType")), Val(GetDsValue(dsRefMon, "GstRate"))), 1, GetDsValue(dsSales, "Currency"), -1, "", Format2Value(GetDsValue(dsDist, "DiscAllowAmt", i)),
                                                            Format2Value(GetDsValue(dsDist, "DiscAllowAmt", i)), 0, 0, 0, 0, 0, 0, 0, 0, "Early Payment Discount for " & GetDsValue(dsDist, "RefType", i) & " ", "",
                                                            "", "", "", "N", 0, 0, "", "", GetDsValue(dsDist, "RefType", i), "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now.Date, Now.Date, vpStaffId, Val(GetDsValue(dsDist, "Code", i)), 0, vSalesDetCode) = False Then
                        MsgBox("Insert Sales Details Error! Generate Error !")
                        cls00Connection.UpdateData("DELETE  FROM m02SalesDet WHERE CODE=" & vSalesDetCode)
                    End If
                    Call cls00Common.pProcessNullFields("m02SalesDet", vpConnStr, "CODE=" & vSalesDetCode)

                    CreditAmount = Format2Value(GetDsValue(dsDist, "DiscAllowAmt", i))
                    CommentsForJrnv = CommentsForJrnv & GetDsValue(dsSales, "VoucherNumber") & "; "
                    Call cls02Jrnv.pGenerateJrnvARIN(JrnvVoucherNumber, GetDsValue(dsDist, "RefType", i), CreditAmount, "")
                Else
                    'Level 2 Early Payment Discount
                    Dim CheckLevel2Exist As Boolean = False
                    Dim ValueOriginal As Decimal = 0
                    Dim ValueBase As Decimal = 0
                    If Val(GetDsValue(dsDist, "EarlyPaymentDiscountPct2", i)) > 0 Then
                        Dim vSalesDetCode2 As Integer = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
                        ValueOriginal = (Val(GetDsValue(dsDist, "UnitOriginal", i)) / (1 - Val(GetDsValue(dsDist, "EarlyPaymentDiscountPct2", i)) / 100)) * (Val(GetDsValue(dsDist, "EarlyPaymentDiscountPct2", i)) / 100)
                        ValueBase = Val(GetDsValue(dsDist, "UnitOriginal", i)) * (Val(GetDsValue(dsDist, "EarlyPaymentDiscountPct2", i)) / 100)

                        If cls02Sales.pSalesDetails_InsertRecords_ForDiscountNote(VoucherNumber, "", "DIST", IIf(DefLedgerExist, GetDsValue(dsDefLedger, "Ledger"), GetDsValue(dsRefMon, "LedgerCode")), IIf(DefLedgerExist, GetDsValue(dsDefLedger, "SubLedger"), GetDsValue(dsRefMon, "SubLedgerCode")), "", vppDiscNotesRefType, IIf(DefLedgerExist, GetDsValue(dsDefLedger, "GSTType"), GetDsValue(dsRefMon, "GST")),
                                                            IIf(DefLedgerExist, cls00GST.Gst_Rate(GetDsValue(dsDefLedger, "GSTType")), Val(GetDsValue(dsRefMon, "GstRate"))), 1, GetDsValue(dsSales, "Currency"), -1, "", ValueOriginal,
                                                            ValueBase, 0, 0, 0, 0, 0, 0, 0, 0, "Early Payment Discount Level 2 for " & GetDsValue(dsDist, "RefType", i) & " ", "",
                                                            "", "", "", "N", 0, 0, "", "", GetDsValue(dsDist, "RefType", i), "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now.Date, Now.Date, vpStaffId, Val(GetDsValue(dsDist, "Code", i)), 0, vSalesDetCode2) = False Then
                            MsgBox("Insert Sales Details Error! Generate Error !")
                            cls00Connection.UpdateData("DELETE  FROM m02SalesDet WHERE CODE=" & vSalesDetCode2)
                        End If
                        CheckLevel2Exist = True
                        Call cls00Common.pProcessNullFields("m02SalesDet", vpConnStr, "CODE=" & vSalesDetCode2)
                    End If

                    'Level 1 Early Payment Discount
                    If CheckLevel2Exist = True Then
                        Dim vSalesDetCode As Integer = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
                        If cls02Sales.pSalesDetails_InsertRecords_ForDiscountNote(VoucherNumber, "", "DIST", IIf(DefLedgerExist, GetDsValue(dsDefLedger, "Ledger"), GetDsValue(dsRefMon, "LedgerCode")), IIf(DefLedgerExist, GetDsValue(dsDefLedger, "SubLedger"), GetDsValue(dsRefMon, "SubLedgerCode")), "", vppDiscNotesRefType, IIf(DefLedgerExist, GetDsValue(dsDefLedger, "GSTType"), GetDsValue(dsRefMon, "GST")),
                                                                IIf(DefLedgerExist, cls00GST.Gst_Rate(GetDsValue(dsDefLedger, "GSTType")), Val(GetDsValue(dsRefMon, "GstRate"))), 1, GetDsValue(dsSales, "Currency"), -1, "", Val(GetDsValue(dsDist, "UnitOriginal", i)) * (Val(GetDsValue(dsDist, "EarlyPaymentDiscountPct", i)) / 100),
                                                                Val(GetDsValue(dsDist, "UnitOriginal", i) + ValueBase) * (Val(GetDsValue(dsDist, "EarlyPaymentDiscountPct", i)) / 100), 0, 0, 0, 0, 0, 0, 0, 0, "Early Payment Discount for " & GetDsValue(dsDist, "RefType", i) & " ", "",
                                                                "", "", "", "N", 0, 0, "", "", GetDsValue(dsDist, "RefType", i), "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now.Date, Now.Date, vpStaffId, Val(GetDsValue(dsDist, "Code", i)), 0, vSalesDetCode) = False Then
                            MsgBox("Insert Sales Details Error! Generate Error !")
                            cls00Connection.UpdateData("DELETE  FROM m02SalesDet WHERE CODE=" & vSalesDetCode)
                        End If
                        Call cls00Common.pProcessNullFields("m02SalesDet", vpConnStr, "CODE=" & vSalesDetCode)
                    Else
                        Dim vSalesDetCode As Integer = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
                        If cls02Sales.pSalesDetails_InsertRecords_ForDiscountNote(VoucherNumber, "", "DIST", IIf(DefLedgerExist, GetDsValue(dsDefLedger, "Ledger"), GetDsValue(dsRefMon, "LedgerCode")), IIf(DefLedgerExist, GetDsValue(dsDefLedger, "SubLedger"), GetDsValue(dsRefMon, "SubLedgerCode")), "", vppDiscNotesRefType, IIf(DefLedgerExist, GetDsValue(dsDefLedger, "GSTType"), GetDsValue(dsRefMon, "GST")),
                                                                IIf(DefLedgerExist, cls00GST.Gst_Rate(GetDsValue(dsDefLedger, "GSTType")), Val(GetDsValue(dsRefMon, "GstRate"))), 1, GetDsValue(dsSales, "Currency"), -1, "", Val(GetDsValue(dsDist, "UnitOriginal", i)) * (Val(GetDsValue(dsDist, "EarlyPaymentDiscountPct", i)) / 100),
                                                                Val(GetDsValue(dsDist, "UnitOriginal", i)) * (Val(GetDsValue(dsDist, "EarlyPaymentDiscountPct", i)) / 100), 0, 0, 0, 0, 0, 0, 0, 0, "Early Payment Discount for " & GetDsValue(dsDist, "RefType", i) & " ", "",
                                                                "", "", "", "N", 0, 0, "", "", GetDsValue(dsDist, "RefType", i), "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now.Date, Now.Date, vpStaffId, Val(GetDsValue(dsDist, "Code", i)), 0, vSalesDetCode) = False Then
                            MsgBox("Insert Sales Details Error! Generate Error !")
                            cls00Connection.UpdateData("DELETE  FROM m02SalesDet WHERE CODE=" & vSalesDetCode)
                        End If
                        Call cls00Common.pProcessNullFields("m02SalesDet", vpConnStr, "CODE=" & vSalesDetCode)
                    End If

                    CreditAmount = Math.Round(Format2Value(GetDsValue(dsSales, "AppliedOriginal") * (Val(GetDsValue(dsDist, "EarlyPaymentDiscountPct", i)) / 100)), 2)
                    If CheckLevel2Exist = True Then
                        Dim Level2AppliedOriginal As Decimal = Format2Value(GetDsValue(dsSales, "AppliedOriginal")) - CreditAmount
                        CreditAmount = CreditAmount + (Level2AppliedOriginal * (Val(GetDsValue(dsDist, "EarlyPaymentDiscountPct2", i)) / 100))
                    End If

                    CommentsForJrnv = CommentsForJrnv & GetDsValue(dsSales, "VoucherNumber") & "; "
                    Call cls02Jrnv.pGenerateJrnvARIN(JrnvVoucherNumber, GetDsValue(dsDist, "RefType", i), CreditAmount, "")

                    dsRefMon.Clear()
                    dsRefMon.Dispose()
                    dsSales.Clear()
                    dsSales.Dispose()
                End If
            Next
            'Update Sales Header comments
            CommentsForJrnv = CommentsForJrnv.TrimEnd(";")
            cls00Connection.UpdateData("UPDATE m02Sales SET Comments='Early Payment Discount for " & CommentsForJrnv & "' WHERE Code=" & vSalesHeaderCode & " ")
            cls00Connection.UpdateData("UPDATE m02Jrnv SET Comments='Early Payment Discount for " & CommentsForJrnv & "' WHERE VoucherNumber='" & JrnvVoucherNumber & "' ")

            Call cls02Sales.UpdateHeaderBASE_GST(VoucherNumber)
            Call cls02GL.UpdateHeader(VoucherNumber, "ARIN")
            Call M02SALES_UPDATE(vSalesHeaderCode, False, True)

            'INSERT JOURNAL VOUCHER FOR DISCOUNT NOTES
            Dim dsDiscountNote As DataSet = cls00Connection.getDataSet("SELECT * FROM m02Sales WHERE Code =" & vSalesHeaderCode & " ")

            Call cls02Jrnv.pGenerateJrnvARIN(JrnvVoucherNumber, VoucherNumber, Format2Value(GetDsValue(dsDiscountNote, "AppliedOriginal")), CommentsForJrnv)
            Call Global.z02Jrnv.m02Jrnv_Update(cls00Common.pGetSqlCode("m02Jrnv", "VoucherNumber", JrnvVoucherNumber, vpConnStr), False)

            dsDiscountNote.Clear()
            dsDiscountNote.Dispose()
            dsSalesForHeaderGenerate.Clear()
            dsSalesForHeaderGenerate.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub m02Recv_Update_NoPrompt(ByVal PCODE As String, Optional pPrompt As Boolean = True)
        Dim DsTemp As New DataSet
        DsTemp = cls00Connection.getDataSet("select * from m02recv where code=" & PCODE)
        If RowCount(DsTemp) <= 0 Then Exit Sub

        Dim strVoucherNumber As String, strErrorCode As String = "", LCode As Integer

        If GetDsValue(DsTemp, "PostStatus") <> "O" Then Exit Sub

        strVoucherNumber = GetDsValue(DsTemp, "VoucherNumber")
        LCode = PCODE

        If cls00Regional.Period_RVLOCKE(GetDsValue(DsTemp, "CalendarPeriod")) = "Y" Then
            If pPrompt Then
                MsgBox("This Calendar Period is LOCKED for AMEND!", vbCritical)
            End If
            GoTo ExitFunction 'Exit Sub
        End If
        If cls02GL.UpdateCheck(strVoucherNumber, "RECV", strErrorCode) = False Then
            If pPrompt Then
                MsgBox("You CANNOT UPDATE this one!" & vbCrLf &
                    cls02GL.UpdateCheckError(strErrorCode), vbCritical)
            End If
            GoTo ExitFunction 'Exit Sub
        End If

        If Vehicle_UpdateCheck(strVoucherNumber, False) = False Then
            Exit Sub
        End If

        If Vehicle_LockStatusCheck(strVoucherNumber, False) = False Then
            Exit Sub
        End If


        Dim strSql As String = "", dsCheckAP As DataSet = Nothing
        strSql = "SELECT * FROM m02Sales WHERE VoucherNumber IN(SELECT RefType FROM m02RecvDet WHERE SubCode = 'ARIN' AND VoucherNumber = N'" & strVoucherNumber & "') AND PostStatus <> 'P' "
        dsCheckAP = cls00Connection.getDataSet(strSql, vpConnStr)
        If RowCount(dsCheckAP) > 0 Then
            If pPrompt Then
                MsgBox("You CANNOT UPDATE Receipt Voucher " & strVoucherNumber & Chr(10) & Chr(13) & "The Sales Applied Status is NOT 'P'")
            End If
            Exit Sub
        End If

        If RowCount(DsTemp) = 1 Then
            If Val(DsTemp.Tables(0).Rows(0)!BaseAmount.ToString) <> Val(DsTemp.Tables(0).Rows(0)!AppliedBase.ToString) Then
                If pPrompt Then
                    Call MsgBox("You CANNOT UPDATE Receipt Voucher " & strVoucherNumber & Chr(13) & Chr(13) & "The Base Amount is NOT EQUAL TO Applied Amount!" & Chr(13) & Chr(13) & "Base Amount" & Chr(9) & Format(Val(DsTemp.Tables(0).Rows(0)!BaseAmount.ToString), "00,000.00") _
                        & Chr(13) & "Applied Amount" & Chr(9) & Format(Val(DsTemp.Tables(0).Rows(0)!AppliedBase.ToString), "00,000.00") & Chr(13) & "Difference" & Chr(9) & Format(Val(DsTemp.Tables(0).Rows(0)!BaseAmount.ToString) - Val(DsTemp.Tables(0).Rows(0)!AppliedBase.ToString), "00,000.00"), vbCritical)
                End If
                GoTo ExitFunction 'Exit Sub
            End If
            Dim DS As New DataSet
            DS = cls00Connection.getDataSet("SELECT BankId, Bank, Branch, Currency FROM m02Bank where bankid=N'" & GetDsValue(DsTemp, "BANKID") & "' ")
            Dim BANKCURR As String = GetDsValue(DS, "Currency")
            DS.Clear()
            DS.Dispose()
            If Trim$(BANKCURR) = Trim$(vppCurrAr) And Trim$(GetDsValue(DsTemp, "ChequeCurrency")) = Trim$(vppCurrAr) And Val(DsTemp.Tables(0).Rows(0)!BaseAmount.ToString) <> Val(DsTemp.Tables(0).Rows(0)!ChequeAmount.ToString) Then
                If pPrompt Then
                    Call MsgBox("You CANNOT UPDATE Receipt Voucher " & strVoucherNumber & Chr(10) & Chr(13) & "The Base Amount is NOT EQUAL TO Cheque Amount!" & Chr(13) & Chr(13) & "Base Amount" & Chr(9) & Format(Val(DsTemp.Tables(0).Rows(0)!BaseAmount.ToString), "00,000.00") _
                    & Chr(13) & "Cheque Amount" & Chr(9) & Format(Val(DsTemp.Tables(0).Rows(0)!ChequeAmount.ToString), "00,000.00") & Chr(13) & "Difference" & Chr(9) & Format(Val(DsTemp.Tables(0).Rows(0)!BaseAmount.ToString) - Val(DsTemp.Tables(0).Rows(0)!ChequeAmount.ToString), "00,000.00"), vbCritical)
                End If
                GoTo ExitFunction 'Exit Sub
            End If
        End If

        If GetDsValue(DsTemp, "vouchernumber") Like "SY*" Then
            If pPrompt Then
                MsgBox("You can not UPDATE a TEMP Receipt!", vbCritical)
            End If
            GoTo ExitFunction 'Exit Sub
        End If

        If pPrompt Then If MsgBox("Are you sure that you want to " & Chr(13) & Chr(13) & "[UPDATE STATUS] for Receipt Voucher " & strVoucherNumber & "?", vbYesNo + vbDefaultButton1) = vbNo Then GoTo ExitFunction

        ' Update Receipt voucher
        cls00Connection.UpdateData("UPDATE m02Recv SET PostStatus='P', LastAddEditStaff='" & vpStaffId & "', LastAddEdit = getDate() WHERE Code = " & LCode & "  ", vpConnStr)

        Try
            Dim dsDist As New DataSet
            dsDist = pRecDist_Recv(strVoucherNumber)

            '[Jackson] ST201402-000230 28022014
            Dim i As Integer
            Dim vPCalPLStockIDList As New List(Of String)
            For i = 0 To dsDist.Tables(0).Rows.Count - 1
                Call Update_RECV(DsTemp, dsDist, "U", i, pPrompt)
                'For every VE* subcode, append with RefType/StockID
                If Left(GetDsValue(dsDist, "SubCode", i), 2) = "VE" Then
                    'If List does not contains RefType
                    If Not vPCalPLStockIDList.Contains(GetDsValue(dsDist, "RefType", i)) Then
                        'Add RefType to List
                        vPCalPLStockIDList.Add(GetDsValue(dsDist, "RefType", i))
                    End If
                End If
            Next i

            'For each Element in  not an empty List
            If vPCalPLStockIDList.Count <> 0 Then
                For Each StockID In vPCalPLStockIDList
                    'Execute Calculate PL
                    cls05VT.PCalPL(StockID, "", "", "")
                Next
            End If
            vPCalPLStockIDList.Clear()
            '[Jackson/] ST201402-000230 28022014
            cls02GL.pFAction(PCODE, "U", "RECV", pPrompt)

            'Save the Action to Event Log
            If vppSysEventLog = "Y" Then
                Call cls07Maintain.EventLog_Insert(vpStaffId, "RECV", GetDsValue(DsTemp, "VoucherNumber"), "UPDATE", Now, GetDsValue(DsTemp, "ChequeAmount"), GetDsValue(DsTemp, "BaseAmount"), 0, GetDsValue(DsTemp, "CustomerCode"), "", PCODE)
            End If

            dsDist.Clear()
            dsDist.Dispose()
            DsTemp.Clear()
            DsTemp.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
ExitFunction:
    End Sub

    Public Function pRecDist_Recv(ByVal vVoucherNumber As String) As DataSet ' To retrieve data from database to display in environment screen
        pRecDist_Recv = Nothing
        Dim strSqlDist As String
        Dim ds02RecvDist As New DataSet
        Try
            strSqlDist = "SELECT * FROM m02RecvDet WHERE VoucherNumber = N'" & vVoucherNumber & "' "
            ds02RecvDist = cls00Connection.getDataSet(strSqlDist, vpConnStr)
            pRecDist_Recv = ds02RecvDist
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Function pNextSequence(ByVal pVoucherNumber As String) As String
        Dim dsTemp As New DataSet
        pNextSequence = ""

        Try
            Dim pSeqJump As Decimal = 0 'Val(cls00Common.pGetFiledValue("m02Recv", "SequenceJump", "VoucherNumber", pVoucherNumber, vpConnStr))
            If pSeqJump = 0 Then pSeqJump = 10
            dsTemp = cls00Connection.getDataSet("SELECT MAX(CAST(REPLACE(Sequence,'-','') AS DECIMAL(18,0))) as M " &
                "FROM m02RecvDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' ", vpConnStr)
            If dsTemp.Tables(0).Rows.Count > 0 Then
                pNextSequence = Format(Val(GetDsValue(dsTemp, "M")) + pSeqJump, "000-000")
            Else
                pNextSequence = "000-000"
            End If
            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z02Recv.pNextSequence> " & ex.Message)
        End Try
    End Function

    Public Function IsReversable(ByVal voucherNumber As String, ByVal isPrompt As Boolean) As Boolean
        IsReversable = False

        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT PostStatus, GlStatus, CalendarPeriod FROM m02Recv WHERE VoucherNumber='" & cls00Regional.String_Filter(voucherNumber) & "'")
            If RowCount(dsTmp) > 0 Then
                If GetDsValue(dsTmp, "GlStatus") = "G" Then
                    If isPrompt Then MsgBox("GL Status for " & voucherNumber & " Is G!")
                    Exit Function
                End If

                If Not GetDsValue(dsTmp, "PostStatus").Equals("P") Then
                    If isPrompt Then MsgBox("Post Status Status for " & voucherNumber & " Is not P!")
                    Exit Function
                End If

                If cls00Regional.Period_RVLOCKE(GetDsValue(dsTmp, "CalendarPeriod")) = "Y" Then
                    If isPrompt Then MsgBox("This Calendar Period is LOCKED for AMEND!")
                    Exit Function
                End If
            End If
        End Using

        IsReversable = True
    End Function

    Public Function IsUpdatable(ByVal receiptDate As Date, ByVal isPrompt As Boolean) As Boolean
        IsUpdatable = False

        If cls00Regional.Period_RVLOCK(cls00Regional.Period_Calendar(receiptDate)) = "Y" Then
            If isPrompt Then MsgBox("This Calendar Period is LOCKED for AMEND!")
            Exit Function
        End If

        IsUpdatable = True
    End Function

    Private Sub pGenerateARCNJournal(ByVal code As Decimal)
        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT A.VoucherNumber, A.ReceiptDate, A.Code, B.RefType, B.LedgerCode, B.Currency, B.ExchangeRate, B.AppliedBase, B.AppliedOriginal, B.LedgerCode, B.SubLedgerCode, B.LedgerName FROM m02Recv A INNER JOIN m02RecvDet B ON A.VoucherNumber=B.VoucherNumber WHERE B.CODE=" & code)
            If RowCount(dsTmp) > 0 Then
                Dim jrnv As mdl02Account.mdl02Jrnv
                Dim journalDate As Date = CDate(GetDsValue(dsTmp, "ReceiptDate"))
                Using dsJrnv As DataSet = cls00Connection.getDataSet("SELECT CODE FROM m02Jrnv WHERE DocuType='RECV' And DocuSubType='APCN' And DocuSubID='" & code & "' And DocuID='" & cls00Regional.String_Filter(GetDsValue(dsTmp, "VoucherNumber")) & "'")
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
                jrnv.DocuType = "RECV"
                jrnv.DocuID = GetDsValue(dsTmp, "VoucherNumber")
                jrnv.DocuCode = code
                jrnv.DocuSubType = "APCN"
                jrnv.DocuSubID = code
                jrnv.Save(vpConnStr)

                Using dsAPCN As DataSet = cls00Connection.getDataSet("SELECT LedgerCode, SubLedgerCode, LedgerName, ContactType, CustCode, CustName, Currency, ExchangeRate, VoucherNumber FROM m02Payable 
                                                                      WHERE VoucherNumber='" & cls00Regional.String_Filter(GetDsValue(dsTmp, "RefType")) & "'")
                    If RowCount(dsAPCN) > 0 Then
                        Dim jrnvDet As mdl02Account.mdl02JrnvDet = New mdl02Account.mdl02JrnvDet(cls02Jrnv.InitSqlCode("m02JrnvDet", "RefType", "StaffId", vpStaffId, vpConnStr))
                        jrnvDet.Create(jrnv.VoucherNumber, "APIN")

                        jrnvDet.RefType = GetDsValue(dsAPCN, "VoucherNumber")
                        jrnvDet.LedgerCode = GetDsValue(dsAPCN, "LedgerCode")
                        jrnvDet.SubLedgerCode = GetDsValue(dsAPCN, "SubLedgerCode")
                        jrnvDet.LedgerName = GetDsValue(dsAPCN, "LedgerName")
                        jrnvDet.ContactType = GetDsValue(dsAPCN, "ContactType")
                        jrnvDet.CustCode = GetDsValue(dsAPCN, "CustCode")
                        jrnvDet.CustName = GetDsValue(dsAPCN, "CustName")
                        jrnvDet.Quantity = 1
                        jrnvDet.Currency = GetDsValue(dsAPCN, "Currency")
                        jrnvDet.ExchangeRate = Val(GetDsValue(dsAPCN, "ExchangeRate"))
                        jrnvDet.CreditOriginal = 0
                        jrnvDet.CreditBase = 0
                        jrnvDet.DebitOriginal = Val(GetDsValue(dsTmp, "AppliedOriginal")) * -1
                        jrnvDet.DebitBase = Val(GetDsValue(dsTmp, "AppliedBase")) * -1

                        jrnvDet.Save(vpConnStr)

                        jrnvDet = New mdl02Account.mdl02JrnvDet(cls02Jrnv.InitSqlCode("m02JrnvDet", "RefType", "StaffId", vpStaffId, vpConnStr))
                        jrnvDet.Create(jrnv.VoucherNumber, "APCN")

                        jrnvDet.RefType = GetDsValue(dsTmp, "VoucherNumber")
                        jrnvDet.LedgerCode = GetDsValue(dsTmp, "LedgerCode")
                        jrnvDet.SubLedgerCode = GetDsValue(dsTmp, "SubLedgerCode")
                        jrnvDet.LedgerName = GetDsValue(dsTmp, "LedgerName")
                        jrnvDet.Quantity = 1
                        jrnvDet.Currency = GetDsValue(dsTmp, "Currency")
                        jrnvDet.ExchangeRate = Val(GetDsValue(dsTmp, "ExchangeRate"))
                        jrnvDet.CreditOriginal = 0
                        jrnvDet.CreditBase = 0
                        jrnvDet.DebitOriginal = Val(GetDsValue(dsTmp, "AppliedOriginal"))
                        jrnvDet.DebitBase = Val(GetDsValue(dsTmp, "AppliedBase"))

                        jrnvDet.Save(vpConnStr)

                        Call cls02GL.UpdateHeader(jrnv.VoucherNumber, "JRNV")
                        Global.z02Jrnv.m02Jrnv_Update(jrnv.Code, False, New z00DocuKey(GetDsValue(dsTmp, "VoucherNumber"), "RECV"))
                    End If
                End Using
            End If
        End Using
    End Sub

    Private Sub pReverseARCNJournal(ByVal voucherNumber As String, ByVal code As Decimal)
        Using dsJrnv As DataSet = cls00Connection.getDataSet("SELECT VoucherNumber, CODE FROM m02Jrnv WHERE DocuType='RECV' And DocuSubType='APCN' And DocuSubID='" & code & "' And DocuID='" & cls00Regional.String_Filter(voucherNumber) & "'")
            If RowCount(dsJrnv) > 0 Then
                Global.z02Jrnv.m02Jrnv_Reverse(Val(GetDsValue(dsJrnv, "CODE")), False, New z00DocuKey(voucherNumber, "RECV"))
                cls00Connection.UpdateData("UPDATE m02Jrnv SET PostStatus='V' WHERE CODE=" & Val(GetDsValue(dsJrnv, "CODE")))
                cls00Connection.UpdateData("DELETE FROM m02JrnvDet WHERE VoucherNumber='" & cls00Regional.String_Filter(GetDsValue(dsJrnv, "VoucherNumber")) & "'")
            End If
        End Using
    End Sub

End Class
