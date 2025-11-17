Option Explicit On

' Standard Libraries
Imports System.Data.SqlClient

' Customize Libraries
Imports ZLibrary
Imports ZLibrary.mGlobal
Imports ZSelection

Public Class z02Jrnv
    Public Sub Jrnv_Detail_Insert(ByVal pVoucherNumber As String, ByVal pSub As String, ByVal pMainRef As String, ByVal pRefType As String, ByVal pDescription As String, _
      ByVal pCurrency As String, ByVal pExchangeRate As Double, ByVal pDebitBase As Double, ByVal pDebitOriginal As Double, ByVal pCreditBase As Double, _
      ByVal pCreditOriginal As Double, ByVal pLedgerCode As String, ByVal pLedgername As String, ByVal pSubType As String, ByVal pTrCode As String, ByVal pSubCat As String, _
      ByVal pExchangePL As String, ByVal pSubLedgerCode As String, ByVal pCostCode As String, ByVal pItemCode As String, ByVal pQuantity As String, ByVal pUnitMs As String, _
      ByVal pContactType As String, ByVal pCustCode As String, ByVal pCustName As String, ByVal pDepartment As String, ByVal pJobOrder As String, ByVal pProspectID As String, _
      ByVal pSubContractID As String, ByVal pClaimReten As String, ByVal pCompanyNoFm As String, ByVal pModuleFm As String, ByVal pVoucherNumberFm As String, _
      ByVal pCompanyNo As String)

        Try
            ' Retrive for the Connection Info by CompanyNo for Multi-Company auto-posting purpose
            Dim strSqlConn As String = ""
            If pCompanyNo <> "" Then
                cls00Connection.setConnStr(vpSqlServer, pCompanyNo)
                strSqlConn = vpConnStrComp
                If strSqlConn = "" Then Exit Sub
            End If

            'Use the current connection info
            If strSqlConn = "" Then strSqlConn = vpConnStr
            Dim strSqlInsert As String = "INSERT INTO  m02JrnvDet (" & _
                        "VoucherNumber, Sub, MainRef, RefType, Description, Currency, ExchangeRate, DebitBase, DebitOriginal, CreditBase, " & _
                        "CreditOriginal, LedgerCode, LedgerName, SubType, TrCode, SubCat, CostCode, ItemCode, Quantity, UnitMs, ContactType, " & _
                        "CustCode, CustName, Department, JobOrder, ProspectID, SubContractID, ClaimReten, CompanyNoFm, ModuleFm, VoucherNumberFm) VALUES ('" & _
                        cls00Regional.String_Filter(pVoucherNumber) & "','" & cls00Regional.String_Filter(pSub) & "','" & cls00Regional.String_Filter(pMainRef) & "','" & _
                        cls00Regional.String_Filter(pRefType) & "','" & cls00Regional.String_Filter(pDescription) & "','" & cls00Regional.String_Filter(pCurrency) & "'," & _
                        pExchangeRate & "," & pDebitBase & "," & pDebitOriginal & " ," & pCreditBase & " ," & pCreditOriginal & ",'" & _
                        cls00Regional.String_Filter(pLedgerCode) & "','" & cls00Regional.String_Filter(pLedgername) & "','" & cls00Regional.String_Filter(pSubType) & "','" & _
                        cls00Regional.String_Filter(pTrCode) & "','" & cls00Regional.String_Filter(pSubCat) & "','" & cls00Regional.String_Filter(pCostCode) & "','" & _
                        cls00Regional.String_Filter(pItemCode) & "','" & cls00Regional.String_Filter(pQuantity) & "','" & cls00Regional.String_Filter(pUnitMs) & "','" & _
                        cls00Regional.String_Filter(pContactType) & "','" & cls00Regional.String_Filter(pCustCode) & "','" & cls00Regional.String_Filter(pCustName) & "','" & _
                        cls00Regional.String_Filter(pDepartment) & "','" & cls00Regional.String_Filter(pJobOrder) & "','" & cls00Regional.String_Filter(pProspectID) & "','" & _
                        cls00Regional.String_Filter(pSubContractID) & "','" & cls00Regional.String_Filter(pClaimReten) & "','" & cls00Regional.String_Filter(pCompanyNoFm) & "','" & _
                        cls00Regional.String_Filter(pModuleFm) & "','" & cls00Regional.String_Filter(pVoucherNumberFm) & "')"

            If cls00Connection.UpdateData(strSqlInsert, strSqlConn) = False Then
                Throw New Exception("insert  jrnvdet  wrong !")
                Exit Sub
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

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

    Public Sub Update_JRNV(ByVal pDsHeader As DataSet, ByVal pDsDetail As DataSet, ByVal pAction As String, ByVal I As Integer)
        Try
            With pDsDetail
                Select Case .Tables(0).Rows(I)!sub.ToString
                    Case "ARIN"
                        Call cls02Sales.Sales_RecalculateHeader_Recv_Jrnv(.Tables(0).Rows(I)!RefType.ToString)
                        If GetDsValue(pDsDetail, "RefType", I).Trim <> "" Then
                            Dim dsHire As New DataSet
                            dsHire = cls00Connection.getDataSet("select * from m21Hire where HireAgmt=N'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "'")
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
                                cls00Connection.UpdateData("update m02JrnvDet set Reminder1stDt=" & Reminder1stDt & ", Reminder2ndDt=" & Reminder2ndDt & ", RepoDt=" & RepoDt & " where code=" & Val(GetDsValue(pDsDetail, "code", I)))
                                cls00Connection.UpdateData("update m21Hire set  Reminder1stDt=null, Reminder2ndDt=null, RepoDt=null where HireAgmt=N'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "'")
                            End If
                        End If
                        If GSAccrualBasic Then
                            Using Ds = cls00Connection.getDataSet("select * from m02Sales A where VoucherNumber=N'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) &
                                                                               "' and DocuID <> ''  ")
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


                    Case "APIN"
                        Call cls02Payable.Payable_RecalculateHeader_Payv_Jrnv(.Tables(0).Rows(I)!RefType.ToString)

                        If cls02Payable.Payable_Exist_Sub_Armotization(GetDsValue(pDsDetail, "RefType", I)) = True Then

                            Dim SqlString As String = "Select B.*, A.CustCode As HdrCustCode, A.SalesDate from m02Payable A left outer join m02PayableDet B on A.VoucherNumber = B.VoucherNumber where A.VoucherNumber = '" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "' " &
                            " AND A.PostStatus = 'P' "

                            Dim dsPayable As DataSet = cls00Connection.getDataSet(SqlString)
                            Call cls02Payv.pCalAPnHPCMComm(GetDsValue(dsPayable, "SubCode"), GetDsValue(dsPayable, "RefType"), pDsHeader, pDsDetail, I, dsPayable, pAction, "JRNV")
                        End If

                        If GSAccrualBasic Then
                            Using Ds = cls00Connection.getDataSet("select * from m02Payable A where VoucherNumber=N'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) &
                                                                               "' and DocuID <> '' and DocuType in ( 'FLIN' , 'FLOT','HPMS' )  ")
                                If RowCount(Ds) > 0 Then
                                    Select Case GetDsValue(Ds, "DocuType")
                                        Case "FLIN"
                                            cls05FT.pRecalculateFlIN_By_SubClass(GetDsValue(Ds, "DocuID"))
                                        Case "FLOT"
                                            cls05FT.pRecalculateFlOT_By_SubClass(GetDsValue(Ds, "DocuID"))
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
                        End If


                    Case "PROJ"
                        If GetDsValue(pDsDetail, "TrCode", I) = "MATR" Then
                            'PROJ + SubContract + Retention, No Transaction
                            If Trim$(GetDsValue(pDsDetail, "SubType", I)) = "SC" And Trim$(GetDsValue(pDsDetail, "SubContractID", I)) <> "" And Trim$(GetDsValue(pDsDetail, "ClaimReten", I)) = "R" Then
                                'Else needed
                            Else
                                If pAction = "U" Then
                                    'Pass in values for SrcModule & SrcSqlCode
                                    Call cls12Project.ProjectTrans_Add(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsDetail, "CostCode", I),
                                        GetDsValue(pDsHeader, "GlPeriod"), GetDsValue(pDsHeader, "CalendarPeriod"), "JRNV",
                                        GetDsValue(pDsHeader, "JournalDate"), GetDsValue(pDsDetail, "VoucherNumber", I), GetDsValue(pDsDetail, "SubType", I),
                                        "", "", GetDsValue(pDsDetail, "Description", I), GetDsValue(pDsDetail, "UnitMs", I),
                                        Val(GetDsValue(pDsDetail, "Quantity", I)), Val(GetDsValue(pDsDetail, "DebitBase", I)) - Val(GetDsValue(pDsDetail, "CreditBase", I)), , ,
                                        "JRNV", GetDsValue(pDsDetail, "code", I), Val(GetDsValue(pDsDetail, "ExchangeRate", I)))
                                Else
                                    Call cls12Project.ProjectTrans_Delete(GetDsValue(pDsDetail, "VoucherNumber", I))
                                End If
                            End If
                        End If

                        If Trim$(GetDsValue(pDsDetail, "SubType", I)) = "SC" And Trim$(GetDsValue(pDsDetail, "SubContractID", I)) <> "" Then
                            Call cls12Project.m12SubContract_Recal_Paid(GetDsValue(pDsDetail, "SubContractID", I))
                        End If
                    Case "CONT"
                        Call cls03ContraMaster.ContraModule_Update4Jrnv(pDsHeader, pDsDetail, I, pAction, "JRNV")
                    Case "RIPC"
                        Select Case pAction.ToUpper
                            Case "U"
                                Call cls21Hire.m21PurchaseCostRentalItem_APIN(pDsHeader, pDsDetail, pAction, I, "JRNV")
                                Call cls21Hire.m21PurchaseCostAssetAccountInfo_APIN(pDsHeader, pDsDetail, pAction, I, "JRNV")
                            Case "R"
                                Call cls21Hire.m21PurchaseCostRentalItem_APIN(pDsHeader, pDsDetail, pAction, I, "JRNV")
                                Call cls21Hire.m21PurchaseCostAssetAccountInfo_APIN(pDsHeader, pDsDetail, pAction, I, "JRNV")
                        End Select
                    Case "HPAA"
                        Call cls05HP.m05Amortization_UpdateTrans(pAction, "JRNV", GetDsValue(pDsDetail, "RefType", I), "HPAA", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "JournalDate"), 0, Val(GetDsValue(pDsDetail, "CreditOriginal", I)))
                        Call cls05HP.m05Amortization_UpdateNextJournalDate("HPAA", GetDsValue(pDsHeader, "JournalDate"), GetDsValue(pDsDetail, "RefType", I))
                    Case "HPAF"
                        Call cls05HP.m05Amortization_UpdateTrans(pAction, "JRNV", GetDsValue(pDsDetail, "RefType", I), "HPAF", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "JournalDate"), 0, Val(GetDsValue(pDsDetail, "CreditOriginal", I)))
                        Call cls05HP.m05Amortization_UpdateNextJournalDate("HPAF", GetDsValue(pDsHeader, "JournalDate"), GetDsValue(pDsDetail, "RefType", I))
                    Case "HPAL"
                        Call cls05HP.m05Amortization_UpdateTrans(pAction, "JRNV", GetDsValue(pDsDetail, "RefType", I), "HPAL", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "JournalDate"), 0, Val(GetDsValue(pDsDetail, "CreditOriginal", I)))
                        Call cls05HP.m05Amortization_UpdateNextJournalDate("HPAL", GetDsValue(pDsHeader, "JournalDate"), GetDsValue(pDsDetail, "RefType", I))
                    Case "PPMT"
                        Select Case pAction.ToUpper
                            Case "U"
                                Call cls02Prepayment.PrePaymentTrans_Insert(GetDsValue(pDsDetail, "RefType", I), "JRNV", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "JournalDate"), 0, Val(GetDsValue(pDsDetail, "CreditBase", I)) - Val(GetDsValue(pDsDetail, "DebitBase", I)), 0, GetDsValue(pDsDetail, "Description", I))
                                Call cls02Prepayment.PrePayment_CalBalance(GetDsValue(pDsDetail, "RefType", I))

                                Dim LastDocDate As String = "null"
                                If IsDate(GetDsValue(pDsHeader, "JournalDate")) Then
                                    If CDate(GetDsValue(pDsHeader, "JournalDate")) > "1900-01-01" Then
                                        LastDocDate = "convert(date,'" & CDate(GetDsValue(pDsHeader, "JournalDate")).ToString("dd/MM/yyyy") & "',103)"
                                    End If
                                End If
                                cls00Connection.UpdateData("update m02PrePayment set LastDocDate=" & LastDocDate & " where PrePaymentID=N'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "'")
                            Case "R"
                                cls00Connection.UpdateData("delete from  m02PrepaymentTrans where PrePaymentID=N'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "' and DocType='JRNV' and DocRef=N'" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "VoucherNumber")) & "' ")
                                Call cls02Prepayment.PrePayment_CalBalance(GetDsValue(pDsDetail, "RefType", I))
                                Dim LastDocDate As String = "null"

                                If IsDate(GetDsValue(pDsHeader, "JournalDate")) Then
                                    If CDate(GetDsValue(pDsHeader, "JournalDate")) > "1900-01-01" Then
                                        Dim dsTrans As New DataSet
                                        dsTrans = cls00Connection.getDataSet("select * from m02PrepaymentTrans where PrePaymentID=N'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "'  and DocType='JRNV' and convert(date,DocDate,103)<convert(date,'" & CDate(GetDsValue(pDsHeader, "JournalDate")).ToString("dd/MM/yyyy") & "',103)  order by DocDate desc")
                                        If RowCount(dsTrans) > 0 Then
                                            If IsDate(GetDsValue(dsTrans, "DocDate")) Then
                                                LastDocDate = "convert(date,'" & CDate(GetDsValue(dsTrans, "DocDate")).ToString("dd/MM/yyyy") & "',103)"
                                            End If
                                        Else
                                            LastDocDate = " null "
                                        End If
                                    End If
                                End If
                                cls00Connection.UpdateData("update m02PrePayment set LastDocDate=" & LastDocDate & " where PrePaymentID=N'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "'")
                        End Select
                    Case "PPMS"
                        Select Case pAction.ToUpper
                            Case "U"
                                Call cls02Prepayment.PrePaymentTrans_Insert(GetDsValue(pDsDetail, "RefType", I), "JRNV", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "JournalDate"), 0, Val(GetDsValue(pDsDetail, "CreditBase", I)) - Val(GetDsValue(pDsDetail, "DebitBase", I)), 0, GetDsValue(pDsDetail, "Description", I), "PPMS")
                                Call cls02Prepayment.PrePayment_CalBalance(GetDsValue(pDsDetail, "RefType", I))
                                Call cls02Prepayment.Prepayment_UpdateSTToS(GetDsValue(pDsDetail, "RefType", I))
                            Case "R"
                                cls00Connection.UpdateData("delete from  m02PrepaymentTrans where PrePaymentID=N'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "' and DocType='JRNV' and DocRef=N'" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "VoucherNumber")) & "' ")
                                Call cls02Prepayment.PrePayment_CalBalance(GetDsValue(pDsDetail, "RefType", I))
                                Call cls02Prepayment.Prepayment_UpdateSTToS(GetDsValue(pDsDetail, "RefType", I))
                        End Select
                    Case "DEPO"
                        Call cls02Deposit.m02DepositTrans_DEPO_Update(pAction, GetDsValue(pDsDetail, "RefType", I), "JRNV", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "JournalDate"), GetDsValue(pDsDetail, "Description", I), Val(GetDsValue(pDsDetail, "CreditBase", I)), Val(GetDsValue(pDsDetail, "CreditOriginal", I)), Val(GetDsValue(pDsDetail, "DebitBase", I)), Val(GetDsValue(pDsDetail, "DebitOriginal", I)), GetDsValue(pDsDetail, "Currency", I), Val(GetDsValue(pDsDetail, "Code", I)), GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsHeader, "PostStatus"))
                    Case "DPCT"
                        Call cls21Depreciation.m21DepreciationTransaction_Insert(pAction, GetDsValue(pDsDetail, "RefType", I), "DPCT", "JRNV", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "JournalDate"), Val(GetDsValue(pDsDetail, "CreditBase", I)), GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsDetail, "Description", I))
                    Case "ASDP"
                        Call cls21Depreciation.m21DepreciationTransaction_Insert_ForAsset(pAction, GetDsValue(pDsDetail, "RefType", I), "ASDP", "JRNV", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "JournalDate"), Val(GetDsValue(pDsDetail, "CreditBase", I)), GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsDetail, "Description", I))
                    Case "RICS"
                        Call cls21Hire.m21CostType_UpdateReverse("JRNV", GetDsValue(pDsHeader, "VoucherNumber"), Val(GetDsValue(pDsDetail, "Code", I)),
                                         GetDsValue(pDsDetail, "LedgerCode", I), "", "",
                                         "", "", GetDsValue(pDsHeader, "JournalDate"),
                                         GetDsValue(pDsHeader, "CalendarPeriod"), GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsDetail, "RefType", I),
                                         GetDsValue(pDsDetail, "CostCode", I), Val(GetDsValue(pDsDetail, "DebitBase", I)) - Val(GetDsValue(pDsDetail, "CreditBase", I)), GetDsValue(pDsDetail, "Description", I),
                                         GetDsValue(pDsDetail, "Description", I), GetDsValue(pDsDetail, "Description", I), pAction)
                End Select
            End With
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub m02JrnvDet_SelectLedgerGroup(ByRef pGroupID As String, ByRef pGrpDetID As String,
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
                If pGroupID <> "" Then 'And cls02GL.COAGroupDetExist(pLedgerCode, pSubLedgerCode, pGroupID) = True 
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
            MsgBox("<z02Jrnv.m02JrnvDet_SelectLedgerGroup> " & ex.Message)
        End Try
    End Sub

    Public Sub Print_Jrnv(ByVal pVouchernumber As String)
        Try
            Dim vVoucherNumber As String, strReport As String, vStatus As String
            Dim ds As DataSet
            ds = cls00Connection.getDataSet(" select * from m02jrnv where vouchernumber='" & cls00Regional.String_Filter(pVouchernumber) & "'")
            If RowCount(ds) <= 0 Then Exit Sub
            vVoucherNumber = pVouchernumber
            strReport = "\02JRNV00.RPT"


            Call cls00Common.Report_Init(vpReportDocument, strReport)

            vStatus = ""
            If GetDsValue(ds, "PostStatus") = "V" Then
                vStatus = "V O I D !"
            Else
                If Val(GetDsValue(ds, "DifferenceBase")) <> 0 Then
                    vStatus = "O U T  O F  B A L A N C E !"
                End If
            End If

            vpReportDocument.SetParameterValue("pCompanyRoc", vppCompanyRoc)
            vpReportDocument.SetParameterValue("pVoucherNumber", vVoucherNumber)
            vpReportDocument.SetParameterValue("pGstRegNos", vppGstRegNos)

            vpReportDocument.SetParameterValue("pCompanyName", vppCompanyName)
            vpReportDocument.SetParameterValue("pCompanyAddress", vppCompanyAddress)
            vpReportDocument.SetParameterValue("pCompanyTel", "Tel: " & vppCompanyTel & " Fax: " & vppCompanyFax)
            vpReportDocument.SetParameterValue("pStatus", vStatus)

            'Select Case vppRptJrnvSize
            '    Case "A5" : crxReport.PaperSize = crPaperA5 : crxReport.PaperOrientation = crLandscape
            '    Case "A4" : crxReport.PaperSize = crPaperA4 : crxReport.PaperOrientation = crPortrait
            '    Case Else : crxReport.PaperSize = crPaperUser : crxReport.PaperOrientation = crDefaultPaperOrientation
            'End Select

            ' Initialize Table Logon Info for crystal report
            ds.Clear() : ds.Dispose()

            Dim Printing As New F00REPORT
            Printing.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source
            Printing.ShowDialog() ' Print report in Crystal Report Viewer
            Printing.Text = Printing.Text & " JOURNAL "
            vpReportDocument.Close()
        Catch ex As Exception
            MsgBox("<f02Jrnv.btnPrint_Click> " & ex.Message)
        End Try
    End Sub

    Public Sub m02Jrnv_UpdateByVoucherNumber(ByVal pVoucherNumber As String)

        Dim dsTmp As DataSet = cls00Connection.getDataSet("select * from m02Jrnv where VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "'")
        If RowCount(dsTmp) > 0 Then
            Call Global.z02Jrnv.m02Jrnv.m02Jrnv_Update(Val(GetDsValue(dsTmp, "code")), False)
        End If

        dsTmp.Clear()
        dsTmp.Dispose()

    End Sub

    Public Sub m02Jrnv_GenerateJrnv(ByVal pSubCode As String, ByVal pReference As String)

        vpError = True
        cls00Regional.ClearAllSearchItems()

        Dim f02GenerateJournal As New Global.z02Jrnv.f02GenerateJournal
        f02GenerateJournal.ShowDialog()
        If vpError = True Then Exit Sub
        f02GenerateJournal.Close()
        f02GenerateJournal.Dispose()

        Dim JournalDate As Date = CDate(vpSearchItem1)
        Dim CreditAmount As Decimal = Val(vpSearchItem2)
        Dim RefType As String = vpSearchItem3
        Dim Comments As String = vpSearchItem4
        Dim Description As String = vpSearchItem5

        Dim VoucherNumber As String = pGenerateJrnvHeader(JournalDate, Comments)
        Call pGenerateJrnvDist(VoucherNumber, RefType, CreditAmount, Description)
        Select Case pSubCode.ToUpper
            Case "ARIN"
                Call pGenerateJrnvARIN(VoucherNumber, pReference, CreditAmount, "")
        End Select

        Call Global.z02Jrnv.m02Jrnv_Update(cls00Common.pGetSqlCode("m02Jrnv", "VoucherNumber", VoucherNumber, vpConnStr), False)
    End Sub

    Public Function pGenerateJrnvHeader(ByVal pJournalDate As Date, ByVal pComments As String) As String
        pGenerateJrnvHeader = ""
        Dim initSql As Decimal = cls02Jrnv.InitSqlCode("m02Jrnv", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
        If initSql = 0 Then Exit Function

        Dim CalendarPeriod As String = cls00Regional.Period_Calendar(pJournalDate)
        Dim VoucherNumber As String = cls00DocControl.DocControl_Add("JV", vppDocWidthJrnv, CalendarPeriod)
        Dim GLPeriod As String = cls00Regional.Period_Accounting(CalendarPeriod)
        Dim BranchID As String = cls03Staff.Staff_getBranch(vpStaffId)

        If DBSetNull2Zero("m02Jrnv", "CODE", initSql) = False Then MsgBox("SET NUMBERIC ERROR !")

        Dim strSql As String = "UPDATE m02Jrnv set " &
                                    " VoucherNumber =@txtVoucherNumber, " &
                                    " CalendarPeriod=@txtCalendarPeriod ," &
                                    " GlPeriod=@txtGlPeriod, " &
                                    " PostStatus=@txtPostStatus, " &
                                    " GlStatus=@txtGlStatus," &
                                    " JournalDate=@mskJournalDate," &
                                    " DebitBase=@txtDebitBase," &
                                    " DebitOriginal=@vDebitOriginal," &
                                    " CreditBase=@txtCreditBase," &
                                    " CreditOriginal=@vCreditOriginal," &
                                    " DifferenceBase=@txtDifferenceBase," &
                                    " Comments=@txtComments, " &
                                    " StaffId=@txtStaffId, " &
                                    " EntryDate=GetDate() , " &
                                    " LastAddEditStaff=@txtLastAddEditStaff, " &
                                    " LastAddEdit=GetDate(), " &
                                    " Branch=@vBranch " &
                                    " WHERE CODE =@CODE "

        'Establish Connection
        Dim conn As New SqlConnection(vpConnStr)
        conn.Open()

        Dim dsFieldLength As New DataSet
        dsFieldLength = pGetTableFields("m02Jrnv", vpConnStr)

        ' Create SQL Command
        Dim cmdSql As SqlCommand = conn.CreateCommand()
        cmdSql.CommandText = strSql

        ' Add Command Parameters 
        cmdSql.Parameters.Add(New SqlParameter("@txtVoucherNumber", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtCalendarPeriod", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtGlPeriod", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtPostStatus", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtGlStatus", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@mskJournalDate", SqlDbType.DateTime))
        cmdSql.Parameters.Add(New SqlParameter("@txtDebitBase", SqlDbType.Decimal))
        cmdSql.Parameters.Add(New SqlParameter("@vDebitOriginal", SqlDbType.Decimal))
        cmdSql.Parameters.Add(New SqlParameter("@txtCreditBase", SqlDbType.Decimal))
        cmdSql.Parameters.Add(New SqlParameter("@vCreditOriginal", SqlDbType.Decimal))
        cmdSql.Parameters.Add(New SqlParameter("@txtDifferenceBase", SqlDbType.Decimal))
        cmdSql.Parameters.Add(New SqlParameter("@txtComments", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtStaffId", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtLastAddEditStaff", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@vBranch", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@code", SqlDbType.Decimal))

        ' Set Parameter Values

        cmdSql.Parameters("@txtVoucherNumber").Value = Strings.Left(VoucherNumber, pGetFieldLength(dsFieldLength, "VoucherNumber"))
        cmdSql.Parameters("@txtCalendarPeriod").Value = Strings.Left(CalendarPeriod, pGetFieldLength(dsFieldLength, "CalendarPeriod"))
        cmdSql.Parameters("@txtPostStatus").Value = Strings.Left("O", pGetFieldLength(dsFieldLength, "PostStatus"))
        cmdSql.Parameters("@txtGlStatus").Value = Strings.Left("O", pGetFieldLength(dsFieldLength, "GlStatus"))
        cmdSql.Parameters("@mskJournalDate").Value = pJournalDate
        cmdSql.Parameters("@txtGlPeriod").Value = Strings.Left(GLPeriod, pGetFieldLength(dsFieldLength, "GlPeriod"))
        cmdSql.Parameters("@txtDebitBase").Value = 0
        cmdSql.Parameters("@txtCreditBase").Value = 0
        cmdSql.Parameters("@txtDifferenceBase").Value = 0
        cmdSql.Parameters("@vDebitOriginal").Value = 0
        cmdSql.Parameters("@vCreditOriginal").Value = 0
        cmdSql.Parameters("@txtComments").Value = Strings.Left(pComments, pGetFieldLength(dsFieldLength, "Comments"))
        cmdSql.Parameters("@txtStaffId").Value = Strings.Left(vpStaffId, pGetFieldLength(dsFieldLength, "StaffId"))
        cmdSql.Parameters("@txtLastAddEditStaff").Value = Strings.Left(vpStaffId, pGetFieldLength(dsFieldLength, "LastAddEditStaff"))
        cmdSql.Parameters("@vBranch").Value = Strings.Left(cls00Regional.Nothing_toString(BranchID), pGetFieldLength(dsFieldLength, "Branch"))
        cmdSql.Parameters("@code").Value = initSql

        ' Execute Query
        cmdSql.ExecuteNonQuery()

        Call cls00Common.pProcessNullFields("m02Jrnv", vpConnStr, "code=" & initSql)

        pGenerateJrnvHeader = VoucherNumber

    End Function

    Private Sub pGenerateJrnvDist(ByVal pVoucherNumber As String, ByVal pRefType As String, ByVal pAmount As Decimal, ByVal pDescription As String)

        Dim initSql As Decimal = cls02Jrnv.InitSqlCode("m02JrnvDet", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
        If initSql = 0 Then Exit Sub

        Dim LedgerCode As String = ""
        Dim SubLedgerCode As String = ""
        Dim LedgerName As String = ""
        Dim GroupID As String = ""
        Dim DetailID As String = ""
        Dim GroupDetName As String = ""

        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT A.LedgerCode, A.SubLedgerCode, B.LedgerName " & _
                                                          "FROM m02RefMonitor A LEFT OUTER JOIN m02ChartOfAccounts B On A.LedgerCode=B.LedgerCode And A.SubLedgerCode=B.SubLedgerCode " & _
                                                          "WHERE A.RefType='" & cls00Regional.String_Filter(pRefType) & "'")

        If RowCount(dsTmp) > 0 Then
            LedgerCode = GetDsValue(dsTmp, "LedgerCode")
            SubLedgerCode = GetDsValue(dsTmp, "SubLedgerCode")
            LedgerName = GetDsValue(dsTmp, "LedgerName")
            Call cls02Jrnv.m02JrnvDet_SelectLedgerGroup(GroupID, DetailID, GroupDetName, LedgerCode, SubLedgerCode)
        End If

        dsTmp.Clear()
        dsTmp.Dispose()

        If DBSetNull2Zero("m02JrnvDet", "Code", initSql) = False Then MsgBox("SET NUMBERIC ERROR !")

        Dim conn As New SqlConnection(vpConnStr)

        Dim strSql As String = " UPDATE m02JrnvDet SET " & _
                                " VoucherNumber =@txtDVoucherNumber, " & _
                                " sub=@txtDSubCode," & _
                                " MainRef =@vDMainRefCode  ," & _
                                " ProspectID =@txtDProspectID  ," & _
                                " JobOrder =@txtDJobOrder  ," & _
                                " TrCode =@txtDTrCode  ," & _
                                " SubCat=@txtDSubCat , " & _
                                " ContactType=@txtDContactType, " & _
                                " CustCode =@txtDCustCode, " & _
                                " CustName =@txtDCustName, " & _
                                " Subtype=@txtDSubtype, " & _
                                " SubContractID=@txtDSubContractID, " & _
                                " ClaimReten=@txtDClaimReten, " & _
                                " Department =@txtDDepartment  ," & _
                                " RefType =@txtDRefType, " & _
                                " LedgerCode=@txtDLedgerCode , " & _
                                " SubLedgerCode=@txtDSubLedgerCode , " & _
                                " LedgerName=@txtDLedgerName , " & _
                                " Description =@txtDDescription, " & _
                                " Currency=@txtDOriginalCurrency , " & _
                                " ExchangeRate=@txtDExchangeRate , " & _
                                " DebitOriginal=@txtDDebitOriginal, " & _
                                " DebitBase=@txtDDebitBase, " & _
                                " CreditOriginal=@txtDCreditOriginal, " & _
                                " CreditBase=@txtDCreditBase, " & _
                                " CostCode=@txtDCostCode, " & _
                                " ItemCode=@txtDItemCode, " & _
                                " UnitMs=@txtDUnitMs, " & _
                                " Quantity=@txtDQuantity, " & _
                                " GroupId=@vDGroupId ," & _
                                " DetailID=@vDDetailID ," & _
                                " STAFFID=@vSTAFFID ," & _
                                " ENTRYDATE=GetDate() ," & _
                                " LASTADDEDIT=GetDate() ," & _
                                " LASTADDEDITSTAFF=@vLASTADDEDITSTAFF ," & _
                                " GrpDetName =@txtDGrpDetName " & _
                                " WHERE Code =@Code "

        ' Establish Connection
        conn.Open()

        Dim dsFieldLength As New DataSet
        dsFieldLength = pGetTableFields("m02JrnvDet", vpConnStr)

        ' Create SQL Command
        Dim cmdSql As SqlCommand = conn.CreateCommand()

        cmdSql.CommandText = strSql
        ' Add Parameters
        cmdSql.Parameters.Add(New SqlParameter("@txtDVoucherNumber", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDSubCode", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@vDMainRefCode", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDProspectID", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDJobOrder", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDTrCode", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDSubCat", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDContactType", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDCustCode", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDCustName", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDSubtype", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDSubContractID", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDClaimReten", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDDepartment", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDRefType", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDLedgerCode", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDSubLedgerCode", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDLedgerName", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDDescription", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDOriginalCurrency", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDExchangeRate", SqlDbType.Decimal))
        cmdSql.Parameters.Add(New SqlParameter("@txtDDebitOriginal", SqlDbType.Decimal))
        cmdSql.Parameters.Add(New SqlParameter("@txtDCreditOriginal", SqlDbType.Decimal))
        cmdSql.Parameters.Add(New SqlParameter("@txtDDebitbase", SqlDbType.Decimal))
        cmdSql.Parameters.Add(New SqlParameter("@txtDCreditbase", SqlDbType.Decimal))
        cmdSql.Parameters.Add(New SqlParameter("@txtDCOSTCODE", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDItemCode", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDQuantity", SqlDbType.Decimal))
        cmdSql.Parameters.Add(New SqlParameter("@txtDUnitMs", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@vDGroupId", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@vDDetailID", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDGrpDetName", SqlDbType.VarChar))

        cmdSql.Parameters.Add(New SqlParameter("@vSTAFFID", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@vLASTADDEDITSTAFF", SqlDbType.VarChar))

        cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal))

        ' Set Parameter 
        cmdSql.Parameters("@txtDVoucherNumber").Value = Strings.Left(pVoucherNumber, pGetFieldLength(dsFieldLength, "VoucherNumber"))
        cmdSql.Parameters("@txtDSubCode").Value = Strings.Left("DIST", pGetFieldLength(dsFieldLength, "sub"))
        cmdSql.Parameters("@vDMainRefCode").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "MainRef"))
        cmdSql.Parameters("@txtDProspectID").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "ProspectID"))
        cmdSql.Parameters("@txtDJobOrder").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "JobOrder"))
        cmdSql.Parameters("@txtDTrCode").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "TrCode"))
        cmdSql.Parameters("@txtDSubCat").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "SubCat"))
        cmdSql.Parameters("@txtDContactType").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "ContactType"))
        cmdSql.Parameters("@txtDCustCode").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "CustCode"))
        cmdSql.Parameters("@txtDCustName").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "CustName"))
        cmdSql.Parameters("@txtDSubtype").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "Subtype"))
        cmdSql.Parameters("@txtDSubContractID").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "SubContractID"))
        cmdSql.Parameters("@txtDClaimReten").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "ClaimReten"))
        cmdSql.Parameters("@txtDDepartment").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "Department"))
        cmdSql.Parameters("@txtDRefType").Value = Strings.Left(pRefType, pGetFieldLength(dsFieldLength, "RefType"))
        cmdSql.Parameters("@txtDLedgerCode").Value = Strings.Left(LedgerCode, pGetFieldLength(dsFieldLength, "LedgerCode"))
        cmdSql.Parameters("@txtDSubLedgerCode").Value = Strings.Left(SubLedgerCode, pGetFieldLength(dsFieldLength, "SubLedgerCode"))
        cmdSql.Parameters("@txtDLedgerName").Value = Strings.Left(LedgerName, pGetFieldLength(dsFieldLength, "LedgerName"))
        cmdSql.Parameters("@txtDDescription").Value = Strings.Left(pDescription, pGetFieldLength(dsFieldLength, "Description"))
        cmdSql.Parameters("@txtDOriginalCurrency").Value = Strings.Left(vppCurrBase, pGetFieldLength(dsFieldLength, "Currency"))
        cmdSql.Parameters("@txtDExchangeRate").Value = 1
        cmdSql.Parameters("@txtDDebitBase").Value = pAmount
        cmdSql.Parameters("@txtDDebitOriginal").Value = pAmount
        cmdSql.Parameters("@txtDCreditBase").Value = 0
        cmdSql.Parameters("@txtDCreditOriginal").Value = 0
        cmdSql.Parameters("@txtDCOSTCODE").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "CostCode"))
        cmdSql.Parameters("@txtDItemCode").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "ItemCode"))
        cmdSql.Parameters("@txtDQuantity").Value = 1
        cmdSql.Parameters("@txtDUnitMs").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "UnitMs"))
        cmdSql.Parameters("@vDGroupId").Value = Strings.Left(GroupID, pGetFieldLength(dsFieldLength, "GroupId"))
        cmdSql.Parameters("@vDDetailID").Value = Strings.Left(DetailID, pGetFieldLength(dsFieldLength, "DetailID"))
        cmdSql.Parameters("@txtDGrpDetName").Value = Strings.Left(GroupDetName, pGetFieldLength(dsFieldLength, "GrpDetName"))
        cmdSql.Parameters("@vSTAFFID").Value = Strings.Left(cls00Regional.Nothing_toString(vpStaffId), pGetFieldLength(dsFieldLength, "STAFFID"))
        cmdSql.Parameters("@vLASTADDEDITSTAFF").Value = Strings.Left(vpStaffId, pGetFieldLength(dsFieldLength, "LASTADDEDITSTAFF"))
        cmdSql.Parameters("@Code").Value = initSql

        ' Execute Query
        cmdSql.ExecuteNonQuery()

        Call cls00Common.pProcessNullFields("m02JrnvDet", vpConnStr, "code=" & initSql)

    End Sub

    Public Sub pGenerateJrnvARIN(ByVal pVoucherNumber As String, ByVal pRefType As String, ByVal pAmount As Decimal, ByVal pDescription As String)

        Dim initSql As Decimal = cls02Jrnv.InitSqlCode("m02JrnvDet", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
        If initSql = 0 Then Exit Sub

        Dim LedgerCode As String = ""
        Dim SubLedgerCode As String = ""
        Dim LedgerName As String = ""
        Dim Description As String = ""
        Dim Currency As String = ""
        Dim ExchangeRate As Decimal = 0
        Dim ContactType As String = "", CustCode As String = "", CustName As String = ""

        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m02Sales " &
                                                          "WHERE VoucherNumber='" & cls00Regional.String_Filter(pRefType) & "'")

        If RowCount(dsTmp) > 0 Then
            LedgerCode = GetDsValue(dsTmp, "LedgerCode")
            SubLedgerCode = GetDsValue(dsTmp, "SubLedgerCode")
            LedgerName = GetDsValue(dsTmp, "LedgerName")
            If pDescription <> "" Then
                Description = GetDsValue(dsTmp, "VoucherNumber") & " " & GetDsValue(dsTmp, "ReferenceOur") & " " & "Early Payment Discount for " & pDescription
            Else
                Description = GetDsValue(dsTmp, "VoucherNumber") & " " & GetDsValue(dsTmp, "ReferenceOur") & " " & GetDsValue(dsTmp, "Comments")
            End If
            Currency = GetDsValue(dsTmp, "Currency")
            ExchangeRate = Val(GetDsValue(dsTmp, "ExchangeRate"))
            If ExchangeRate = 0 Then ExchangeRate = 1
            ContactType = GetDsValue(dsTmp, "ContactType")
            CustCode = GetDsValue(dsTmp, "CustCode")
            CustName = GetDsValue(dsTmp, "CustName")
        End If

        dsTmp.Clear()
        dsTmp.Dispose()

        If DBSetNull2Zero("m02JrnvDet", "Code", initSql) = False Then MsgBox("SET NUMBERIC ERROR !")

        Dim conn As New SqlConnection(vpConnStr)

        Dim strSql As String = " UPDATE m02JrnvDet SET " &
                                " VoucherNumber =@txtDVoucherNumber, " &
                                " sub=@txtDSubCode," &
                                " MainRef =@vDMainRefCode  ," &
                                " ProspectID =@txtDProspectID  ," &
                                " JobOrder =@txtDJobOrder  ," &
                                " TrCode =@txtDTrCode  ," &
                                " SubCat=@txtDSubCat , " &
                                " ContactType=@txtDContactType, " &
                                " CustCode =@txtDCustCode, " &
                                " CustName =@txtDCustName, " &
                                " Subtype=@txtDSubtype, " &
                                " SubContractID=@txtDSubContractID, " &
                                " ClaimReten=@txtDClaimReten, " &
                                " Department =@txtDDepartment  ," &
                                " RefType =@txtDRefType, " &
                                " LedgerCode=@txtDLedgerCode , " &
                                " SubLedgerCode=@txtDSubLedgerCode , " &
                                " LedgerName=@txtDLedgerName , " &
                                " Description =@txtDDescription, " &
                                " Currency=@txtDOriginalCurrency , " &
                                " ExchangeRate=@txtDExchangeRate , " &
                                " DebitOriginal=@txtDDebitOriginal, " &
                                " DebitBase=@txtDDebitBase, " &
                                " CreditOriginal=@txtDCreditOriginal, " &
                                " CreditBase=@txtDCreditBase, " &
                                " CostCode=@txtDCostCode, " &
                                " ItemCode=@txtDItemCode, " &
                                " UnitMs=@txtDUnitMs, " &
                                " Quantity=@txtDQuantity, " &
                                " GroupId=@vDGroupId ," &
                                " DetailID=@vDDetailID ," &
                                " STAFFID=@vSTAFFID ," &
                                " ENTRYDATE=GetDate() ," &
                                " LASTADDEDIT=GetDate() ," &
                                " LASTADDEDITSTAFF=@vLASTADDEDITSTAFF ," &
                                " GrpDetName =@txtDGrpDetName " &
                                " WHERE Code =@Code "

        ' Establish Connection
        conn.Open()

        Dim dsFieldLength As New DataSet
        dsFieldLength = pGetTableFields("m02JrnvDet", vpConnStr)

        ' Create SQL Command
        Dim cmdSql As SqlCommand = conn.CreateCommand()

        cmdSql.CommandText = strSql
        ' Add Parameters
        cmdSql.Parameters.Add(New SqlParameter("@txtDVoucherNumber", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDSubCode", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@vDMainRefCode", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDProspectID", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDJobOrder", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDTrCode", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDSubCat", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDContactType", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDCustCode", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDCustName", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDSubtype", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDSubContractID", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDClaimReten", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDDepartment", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDRefType", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDLedgerCode", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDSubLedgerCode", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDLedgerName", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDDescription", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDOriginalCurrency", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDExchangeRate", SqlDbType.Decimal))
        cmdSql.Parameters.Add(New SqlParameter("@txtDDebitOriginal", SqlDbType.Decimal))
        cmdSql.Parameters.Add(New SqlParameter("@txtDCreditOriginal", SqlDbType.Decimal))
        cmdSql.Parameters.Add(New SqlParameter("@txtDDebitbase", SqlDbType.Decimal))
        cmdSql.Parameters.Add(New SqlParameter("@txtDCreditbase", SqlDbType.Decimal))
        cmdSql.Parameters.Add(New SqlParameter("@txtDCOSTCODE", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDItemCode", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDQuantity", SqlDbType.Decimal))
        cmdSql.Parameters.Add(New SqlParameter("@txtDUnitMs", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@vDGroupId", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@vDDetailID", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtDGrpDetName", SqlDbType.VarChar))

        cmdSql.Parameters.Add(New SqlParameter("@vSTAFFID", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@vLASTADDEDITSTAFF", SqlDbType.VarChar))

        cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal))

        ' Set Parameter 
        cmdSql.Parameters("@txtDVoucherNumber").Value = Strings.Left(pVoucherNumber, pGetFieldLength(dsFieldLength, "VoucherNumber"))
        cmdSql.Parameters("@txtDSubCode").Value = Strings.Left("ARIN", pGetFieldLength(dsFieldLength, "sub"))
        cmdSql.Parameters("@vDMainRefCode").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "MainRef"))
        cmdSql.Parameters("@txtDProspectID").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "ProspectID"))
        cmdSql.Parameters("@txtDJobOrder").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "JobOrder"))
        cmdSql.Parameters("@txtDTrCode").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "TrCode"))
        cmdSql.Parameters("@txtDSubCat").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "SubCat"))
        cmdSql.Parameters("@txtDContactType").Value = Strings.Left(ContactType, pGetFieldLength(dsFieldLength, "ContactType"))
        cmdSql.Parameters("@txtDCustCode").Value = Strings.Left(CustCode, pGetFieldLength(dsFieldLength, "CustCode"))
        cmdSql.Parameters("@txtDCustName").Value = Strings.Left(CustName, pGetFieldLength(dsFieldLength, "CustName"))
        cmdSql.Parameters("@txtDSubtype").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "Subtype"))
        cmdSql.Parameters("@txtDSubContractID").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "SubContractID"))
        cmdSql.Parameters("@txtDClaimReten").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "ClaimReten"))
        cmdSql.Parameters("@txtDDepartment").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "Department"))
        cmdSql.Parameters("@txtDRefType").Value = Strings.Left(pRefType, pGetFieldLength(dsFieldLength, "RefType"))
        cmdSql.Parameters("@txtDLedgerCode").Value = Strings.Left(LedgerCode, pGetFieldLength(dsFieldLength, "LedgerCode"))
        cmdSql.Parameters("@txtDSubLedgerCode").Value = Strings.Left(SubLedgerCode, pGetFieldLength(dsFieldLength, "SubLedgerCode"))
        cmdSql.Parameters("@txtDLedgerName").Value = Strings.Left(LedgerName, pGetFieldLength(dsFieldLength, "LedgerName"))
        cmdSql.Parameters("@txtDDescription").Value = Strings.Left(Description, pGetFieldLength(dsFieldLength, "Description"))
        cmdSql.Parameters("@txtDOriginalCurrency").Value = Strings.Left(Currency, pGetFieldLength(dsFieldLength, "Currency"))
        cmdSql.Parameters("@txtDExchangeRate").Value = ExchangeRate
        cmdSql.Parameters("@txtDDebitBase").Value = 0
        cmdSql.Parameters("@txtDDebitOriginal").Value = 0
        cmdSql.Parameters("@txtDCreditBase").Value = pAmount
        cmdSql.Parameters("@txtDCreditOriginal").Value = pAmount / ExchangeRate
        cmdSql.Parameters("@txtDCOSTCODE").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "CostCode"))
        cmdSql.Parameters("@txtDItemCode").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "ItemCode"))
        cmdSql.Parameters("@txtDQuantity").Value = 1
        cmdSql.Parameters("@txtDUnitMs").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "UnitMs"))
        cmdSql.Parameters("@vDGroupId").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "GroupId"))
        cmdSql.Parameters("@vDDetailID").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "DetailID"))
        cmdSql.Parameters("@txtDGrpDetName").Value = Strings.Left("", pGetFieldLength(dsFieldLength, "GrpDetName"))
        cmdSql.Parameters("@vSTAFFID").Value = Strings.Left(cls00Regional.Nothing_toString(vpStaffId), pGetFieldLength(dsFieldLength, "STAFFID"))
        cmdSql.Parameters("@vLASTADDEDITSTAFF").Value = Strings.Left(vpStaffId, pGetFieldLength(dsFieldLength, "LASTADDEDITSTAFF"))
        cmdSql.Parameters("@Code").Value = initSql

        ' Execute Query
        cmdSql.ExecuteNonQuery()

        Call cls00Common.pProcessNullFields("m02JrnvDet", vpConnStr, "code=" & initSql)

    End Sub

    Public Function pGenerateJrnvHeader_DiscountNotes(ByVal Comments As String, ByVal pDs02Recv As DataSet) As String
        pGenerateJrnvHeader_DiscountNotes = ""
        Dim initSql As Decimal = cls02Jrnv.InitSqlCode("m02Jrnv", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
        If initSql = 0 Then Exit Function

        Dim CalendarPeriod As String = cls00Regional.Period_Calendar(GetDsValue(pDs02Recv, "ReceiptDate"))
        Dim VoucherNumber As String = cls00DocControl.DocControl_Add("JV", vppDocWidthJrnv, CalendarPeriod)
        Dim GLPeriod As String = cls00Regional.Period_Accounting(CalendarPeriod)
        Dim BranchID As String = cls03Staff.Staff_getBranch(vpStaffId)

        If DBSetNull2Zero("m02Jrnv", "CODE", initSql) = False Then MsgBox("SET NUMBERIC ERROR !")

        Dim strSql As String = "UPDATE m02Jrnv set " &
                                    " VoucherNumber =@txtVoucherNumber, " &
                                    " CalendarPeriod=@txtCalendarPeriod ," &
                                    " GlPeriod=@txtGlPeriod, " &
                                    " PostStatus=@txtPostStatus, " &
                                    " GlStatus=@txtGlStatus," &
                                    " JournalDate=@mskJournalDate," &
                                    " DebitBase=@txtDebitBase," &
                                    " DebitOriginal=@vDebitOriginal," &
                                    " CreditBase=@txtCreditBase," &
                                    " CreditOriginal=@vCreditOriginal," &
                                    " DifferenceBase=@txtDifferenceBase," &
                                    " Comments=@txtComments, " &
                                    " StaffId=@txtStaffId, " &
                                    " Source=@txtSource, " &
                                    " SourceRef=@txtSourceRef, " &
                                    " EntryDate=GetDate() , " &
                                    " LastAddEditStaff=@txtLastAddEditStaff, " &
                                    " LastAddEdit=GetDate(), " &
                                    " Branch=@vBranch " &
                                    " WHERE CODE =@CODE "

        'Establish Connection
        Dim conn As New SqlConnection(vpConnStr)
        conn.Open()

        Dim dsFieldLength As New DataSet
        dsFieldLength = pGetTableFields("m02Jrnv", vpConnStr)

        ' Create SQL Command
        Dim cmdSql As SqlCommand = conn.CreateCommand()
        cmdSql.CommandText = strSql

        ' Add Command Parameters 
        cmdSql.Parameters.Add(New SqlParameter("@txtVoucherNumber", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtCalendarPeriod", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtGlPeriod", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtPostStatus", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtGlStatus", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@mskJournalDate", SqlDbType.DateTime))
        cmdSql.Parameters.Add(New SqlParameter("@txtDebitBase", SqlDbType.Decimal))
        cmdSql.Parameters.Add(New SqlParameter("@vDebitOriginal", SqlDbType.Decimal))
        cmdSql.Parameters.Add(New SqlParameter("@txtCreditBase", SqlDbType.Decimal))
        cmdSql.Parameters.Add(New SqlParameter("@vCreditOriginal", SqlDbType.Decimal))
        cmdSql.Parameters.Add(New SqlParameter("@txtDifferenceBase", SqlDbType.Decimal))
        cmdSql.Parameters.Add(New SqlParameter("@txtComments", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtStaffId", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtSource", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtSourceRef", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@txtLastAddEditStaff", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@vBranch", SqlDbType.VarChar))
        cmdSql.Parameters.Add(New SqlParameter("@code", SqlDbType.Decimal))

        ' Set Parameter Values

        cmdSql.Parameters("@txtVoucherNumber").Value = Strings.Left(VoucherNumber, pGetFieldLength(dsFieldLength, "VoucherNumber"))
        cmdSql.Parameters("@txtCalendarPeriod").Value = Strings.Left(CalendarPeriod, pGetFieldLength(dsFieldLength, "CalendarPeriod"))
        cmdSql.Parameters("@txtPostStatus").Value = Strings.Left("O", pGetFieldLength(dsFieldLength, "PostStatus"))
        cmdSql.Parameters("@txtGlStatus").Value = Strings.Left("O", pGetFieldLength(dsFieldLength, "GlStatus"))
        cmdSql.Parameters("@mskJournalDate").Value = GetDsValue(pDs02Recv, "ReceiptDate")
        cmdSql.Parameters("@txtGlPeriod").Value = Strings.Left(GLPeriod, pGetFieldLength(dsFieldLength, "GlPeriod"))
        cmdSql.Parameters("@txtDebitBase").Value = 0
        cmdSql.Parameters("@txtCreditBase").Value = 0
        cmdSql.Parameters("@txtDifferenceBase").Value = 0
        cmdSql.Parameters("@vDebitOriginal").Value = 0
        cmdSql.Parameters("@vCreditOriginal").Value = 0
        cmdSql.Parameters("@txtComments").Value = Strings.Left("Early Payment Discount for " & Comments & " ", pGetFieldLength(dsFieldLength, "Comments"))
        cmdSql.Parameters("@txtStaffId").Value = Strings.Left(vpStaffId, pGetFieldLength(dsFieldLength, "StaffId"))
        cmdSql.Parameters("@txtSource").Value = Strings.Left("REDC", pGetFieldLength(dsFieldLength, "Source"))
        cmdSql.Parameters("@txtSourceRef").Value = Strings.Left(GetDsValue(pDs02Recv, "VoucherNumber"), pGetFieldLength(dsFieldLength, "SourceRef"))
        cmdSql.Parameters("@txtLastAddEditStaff").Value = Strings.Left(vpStaffId, pGetFieldLength(dsFieldLength, "LastAddEditStaff"))
        cmdSql.Parameters("@vBranch").Value = Strings.Left(cls00Regional.Nothing_toString(BranchID), pGetFieldLength(dsFieldLength, "Branch"))
        cmdSql.Parameters("@code").Value = initSql

        ' Execute Query
        cmdSql.ExecuteNonQuery()

        Call cls00Common.pProcessNullFields("m02Jrnv", vpConnStr, "code=" & initSql)

        pGenerateJrnvHeader_DiscountNotes = VoucherNumber

    End Function

#Region "DOCU COLUMNS USED"

    Public Function IsReversable(ByVal voucherNumber As String, ByVal isPrompt As Boolean) As Boolean
        IsReversable = False

        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT PostStatus, GlStatus, CalendarPeriod FROM m02Jrnv WHERE VoucherNumber='" & cls00Regional.String_Filter(voucherNumber) & "'")
            If RowCount(dsTmp) > 0 Then
                If GetDsValue(dsTmp, "GlStatus") = "G" Then
                    If isPrompt Then MsgBox("GL Status for " & voucherNumber & " Is G!")
                    Exit Function
                End If

                If Not GetDsValue(dsTmp, "PostStatus").Equals("P") Then
                    If isPrompt Then MsgBox("Post Status Status for " & voucherNumber & " Is not P!")
                    Exit Function
                End If

                If cls00Regional.Period_JNLOCKE(GetDsValue(dsTmp, "CalendarPeriod")) = "Y" Then
                    If isPrompt Then MsgBox("This Calendar Period is LOCKED for AMEND!")
                    Exit Function
                End If
            End If
        End Using

        IsReversable = True
    End Function

    Public Function IsUpdatable(ByVal journalDate As Date, ByVal isPrompt As Boolean) As Boolean
        IsUpdatable = False

        If cls00Regional.Period_JNLOCKE(cls00Regional.Period_Calendar(journalDate)) = "Y" Then
            If isPrompt Then MsgBox("This Calendar Period is LOCKED for AMEND!")
            Exit Function
        End If

        IsUpdatable = True
    End Function

#End Region

End Class
