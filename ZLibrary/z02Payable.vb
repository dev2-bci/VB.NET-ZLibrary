Option Explicit On

Imports System.Data.SqlClient
Imports ZLibrary
Imports ZLibrary.mGlobal
Imports ZSelection
Imports System.Windows.Forms
Imports z02Payv

Public Class z02Payable

    Public Function InitSqlCode(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode = 0

        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", vpConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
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
            MsgBox("<z02Payable.InitSqlCode> " & ex.Message)
        End Try
    End Function

    Public Sub Update_APIN(ByVal pDsHeader As DataSet, ByVal pDsDetail As DataSet, ByVal pAction As String, ByVal I As Integer)
        Try
            Dim vModuleX As String = ""

            With pDsDetail
                Select Case .Tables(0).Rows(I)!SubCode.ToString
                    Case "LWCS"
                        Call cls08Law.CaseDisb_LWCS(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "CostCode", I), GetDsValue(pDsDetail, "Quantity", I), GetDsValue(pDsDetail, "ValueBase", I), "APIN", pAction)
                    Case "PROJ"
                        Select Case pAction
                            Case "U"
                                If GetDsValue(pDsDetail, "PONumber", I) = "" Then
                                    vModuleX = "APIN"
                                Else
                                    vModuleX = "APPO"
                                End If

                                'Get the Project Transaction Description
                                Dim vUpdateDesc As String
                                vUpdateDesc = Left(GetDsValue(pDsHeader, "CustName"), 20) & " " &
                                              GetDsValue(pDsDetail, "Description", I)

                                'Pass in value for SrcModule & SrcSqlCode fields
                                Call cls12Project.ProjectTrans_Add(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsDetail, "CostCode", I),
                                    GetDsValue(pDsHeader, "GlPeriod"), GetDsValue(pDsHeader, "CalendarPeriod"), vModuleX,
                                     GetDsValue(pDsHeader, "Salesdate"), GetDsValue(pDsDetail, "VoucherNumber", I), GetDsValue(pDsDetail, "SubType", I),
                                    GetDsValue(pDsHeader, "ContactType"), GetDsValue(pDsHeader, "CustCode"), vUpdateDesc,
                                    GetDsValue(pDsDetail, "UnitMs", I), GetDsValue(pDsDetail, "Quantity", I), GetDsValue(pDsDetail, "ValueOriginal", I), , , vModuleX, GetDsValue(pDsDetail, "code", I), Val(GetDsValue(pDsDetail, "ExchangeRate", I)))
                            Case "R"
                                Call cls12Project.ProjectTrans_Delete(GetDsValue(pDsDetail, "VoucherNumber", I))
                        End Select

                        If Trim$(GetDsValue(pDsDetail, "SubType", I)) = "SC" And Trim$(GetDsValue(pDsDetail, "SubContractID", I)) <> "" Then
                            Call cls12Project.m12SubContract_Recal_Paid(GetDsValue(pDsDetail, "SubContractID", I))
                        End If

                        If vppZProjectCostRecalc = "Y" Then cls12Project.Accounting_Update4SubPROJ_Recalculate("APIN", GetDsValue(pDsDetail, "REFTYPE", I), GetDsValue(pDsDetail, "COSTCODE", I), GetDsValue(pDsDetail, "ITEMCODE", I))

                    Case "GRNT"
                        Call cls14Stock.m14GRN_AP_Update(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "VoucherNumber", I), Val(GetDsValue(pDsDetail, "ValueOriginal", I)), Val(GetDsValue(pDsDetail, "AppliedOriginal", I)), pAction, GetDsValue(pDsHeader, "ReferenceYour"), GetDsValue(pDsHeader, "Salesdate"))
                    Case "VESL"
                        Call cls05ZWheels.VHP01_HPVPTS01_UPDATE(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "subcode", I), "R", GetDsValue(pDsDetail, "VoucherNumber", I), CDate(GetDsValue(pDsHeader, "Salesdate")), -Val(GetDsValue(pDsDetail, "AppliedBase", I)), GetDsValue(pDsDetail, "VoucherNumber", I), CDate(GetDsValue(pDsHeader, "Salesdate")), GetDsValue(pDsDetail, "Description", I), "ZA", pAction, "APIN", IIf(IsDate(GetDsValue(pDsHeader, "EntryDate")) = False, CDate(GetDsValue(pDsHeader, "Salesdate")), GetDsValue(pDsHeader, "EntryDate")), -Val(GetDsValue(pDsDetail, "AppliedOriginal", I)), GetDsValue(pDsDetail, "CURRENCY", I), GetDsValue(pDsDetail, "ItemCode", I), "") 'ValueBase ->AppliedBase ValueOriginal->AppliedOriginal  '[CHENGWENKAI]ST201305-120 1012 25052013
                        Call cls05VT.pRecalculateStockMaster_4SalesAgreement(GetDsValue(pDsDetail, "RefType", I))
                    Case "VEST"
                        If GetDsValue(pDsDetail, "SubType", I).ToUpper = "BRCS" Then
                            Call cls05ZWheels.VHP01_HPVPCOS01_Update(GetDsValue(pDsDetail, "RefType", I), Val(GetDsValue(pDsDetail, "ValueBase", I)), GetDsValue(pDsDetail, "Gst", I), Val(GetDsValue(pDsDetail, "GSTBase", I)), GetDsValue(pDsDetail, "VoucherNumber", I), "", "APIN", pAction, "ZA", GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsDetail, "Description", I), GetDsValue(pDsHeader, "CustCode"), "")
                        ElseIf GetDsValue(pDsDetail, "SubType", I).ToUpper = "OTIC" Then
                            Call cls05ZWheels.VHP01_HPVPCOS01_Update(GetDsValue(pDsDetail, "RefType", I), -Val(GetDsValue(pDsDetail, "ValueBase", I)), GetDsValue(pDsDetail, "Gst", I), -Val(GetDsValue(pDsDetail, "GSTBase", I)), GetDsValue(pDsDetail, "VoucherNumber", I), "MISC", "APIN", pAction, "ZA", GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsDetail, "Description", I), GetDsValue(pDsHeader, "CustCode"), "")
                        Else
                            Call cls05ZWheels.VHP01_HPVCOS01_UPDATE(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsHeader, "CustCode"), GetDsValue(pDsHeader, "CustName"), GetDsValue(pDsDetail, "VoucherNumber", I), GetDsValue(pDsHeader, "Salesdate"), GetDsValue(pDsDetail, "Description", I), "", GetDsValue(pDsDetail, "Comments", I), Val(GetDsValue(pDsDetail, "ValueBase", I)), GetDsValue(pDsDetail, "Gst", I), Val(GetDsValue(pDsDetail, "GSTBase", I)), GetDsValue(pDsHeader, "ReferenceYour"), IIf(IsDate(GetDsValue(pDsHeader, "EntryDate")) = False, GetDsValue(pDsHeader, "Salesdate"), GetDsValue(pDsHeader, "EntryDate")), "ZA", "APIN", pAction, GetDsValue(pDsDetail, "Code", I))
                        End If
                    Case "VEPU"
                        Call cls05ZWheels.VHP01_HPVPTS01_UPDATE(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "subcode", I), "P", GetDsValue(pDsDetail, "VoucherNumber", I), CDate(GetDsValue(pDsHeader, "Salesdate")), Val(GetDsValue(pDsDetail, "AppliedBase", I)), GetDsValue(pDsHeader, "ReferenceYour"), CDate(GetDsValue(pDsHeader, "Salesdate")), GetDsValue(pDsDetail, "Description", I), "ZA", pAction, "APIN", IIf(IsDate(GetDsValue(pDsHeader, "EntryDate")) = False, CDate(GetDsValue(pDsHeader, "Salesdate")), GetDsValue(pDsHeader, "EntryDate")), Val(GetDsValue(pDsDetail, "AppliedOriginal", I)), GetDsValue(pDsDetail, "CURRENCY", I), GetDsValue(pDsDetail, "ItemCode", I), "") 'ValueBase ->AppliedBase ValueOriginal->AppliedOriginal  '[CHENGWENKAI]ST201305-120 1012 25052013
                        Call cls05VT.pRecalculateStockMaster(GetDsValue(pDsDetail, "RefType", I))
                    Case "VEPO"
                        Call cls05VT.pGeneratePAFromAP(pDsHeader, pDsDetail, I, pAction)
                    Case "VEFL"
                        Call cls05ZWheels.VHP01_HPINVT01_RECAL_FLOORINTEREST(GetDsValue(pDsDetail, "RefType", I))
                    Case "VEIP"
                        If Trim(GetDsValue(pDsDetail, "RefType", I)).StartsWith("ZWPA:") = False Then
                            Call cls05ZWheels.VHP01_HPVIDT01_UPDATE(GetDsValue(pDsDetail, "RefType", I), "P", GetDsValue(pDsDetail, "VoucherNumber", I), CDate(GetDsValue(pDsHeader, "Salesdate")), Val(GetDsValue(pDsDetail, "ValueBase", I)), Val(GetDsValue(pDsDetail, "GSTBase", I)), GetDsValue(pDsDetail, "Description", I), "ZA", GetDsValue(pDsDetail, "subcode", I), GetDsValue(pDsDetail, "ItemCode", I), pAction, "APIN", IIf(IsDate(GetDsValue(pDsHeader, "EntryDate")) = False, CDate(GetDsValue(pDsHeader, "Salesdate")), GetDsValue(pDsHeader, "EntryDate")),, GetDsValue(pDsHeader, "CustCode"), GetDsValue(pDsHeader, "CustName"))
                        End If
                    Case "VECM"
                        If GSPostBrokerCommFromSP = True And GetDsValue(pDsDetail, "ItemCode", I).ToUpper = "BRCOMM" And GetDsValue(pDsDetail, "RefType", I).Trim <> "" And GetDsValue(pDsDetail, "subtype", I).Trim <> "" Then
                            Call cls05VT.pUpdateVSBroker(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "SubType", I), Val(GetDsValue(pDsDetail, "ValueBase", I)))
                        End If
                        If GetDsValue(pDsDetail, "ItemCode", I) = "BRCOMM" Or GetDsValue(pDsDetail, "ItemCode", I) = "SALESCOM" Or GetDsValue(pDsDetail, "ItemCode", I) = "PURCOM" Then
                            Call cls05ZWheels.VHP01_HPVCMM01_UPDATE(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "subcode", I), GetDsValue(pDsDetail, "SubType", I), Strings.Left(GetDsValue(pDsDetail, "ItemCode", I), 1), Val(GetDsValue(pDsDetail, "ValueBase", I)), Val(GetDsValue(pDsDetail, "ValueBase", I)), CDate(GetDsValue(pDsHeader, "SalesDate")), "", "ZA", "APIN", GetDsValue(pDsHeader, "VoucherNumber"), pAction, GetDsValue(pDsDetail, "ITEMSUBCODE", I), GetDsValue(pDsDetail, "Description", I), Val(GetDsValue(pDsDetail, "RefSQLID", I)), Val(GetDsValue(pDsDetail, "Code", I)))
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
                            Call cls05ZWheels.VHP01_HPVCMM01_UPDATE(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "subcode", I), GetDsValue(pDsDetail, "SubType", I), Type, Val(GetDsValue(pDsDetail, "ValueBase", I)), Val(GetDsValue(pDsDetail, "ValueBase", I)), CDate(GetDsValue(pDsHeader, "SalesDate")), "", "ZA", "APIN", GetDsValue(pDsHeader, "VoucherNumber"), pAction, GetDsValue(pDsDetail, "ITEMSUBCODE", I), GetDsValue(pDsDetail, "Description", I), Val(GetDsValue(pDsDetail, "RefSQLID", I)), Val(GetDsValue(pDsDetail, "Code", I)))
                            Call cls05ZWheels.VHP01_HPVECM_COMMISSION(GetDsValue(pDsDetail, "RefType", I), "")
                        Else
                            Call cls05ZWheels.VHP01_HPVCMM01_UPDATE(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "subcode", I), GetDsValue(pDsDetail, "SubType", I), "P", Val(GetDsValue(pDsDetail, "ValueBase", I)), Val(GetDsValue(pDsDetail, "ValueBase", I)), CDate(GetDsValue(pDsHeader, "SalesDate")), "", "ZA", "APIN", GetDsValue(pDsHeader, "VoucherNumber"), pAction, GetDsValue(pDsDetail, "ITEMSUBCODE", I), GetDsValue(pDsDetail, "Description", I), Val(GetDsValue(pDsDetail, "RefSQLID", I)), Val(GetDsValue(pDsDetail, "Code", I)))
                        End If
                        Call cls05VT.VCMM_APIN(pDsHeader, pDsDetail, I)
                    Case "MISL"
                        Call cls05MI.MISL(pDsHeader, pDsDetail, I, "APIN")
                    Case "HPCS"
                        Call cls05HP.VHP01_ZWAddCharges_Update("HPHI", GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "CostCode", I),
                            GetDsValue(pDsHeader, "SalesDate"), GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsDetail, "ItemCode", I) & "",
                            (-1 * Val(GetDsValue(pDsDetail, "ValueBase", I))), GetDsValue(pDsDetail, "Description", I), "ZA", "APIN", GetDsValue(pDsDetail, "code", I),
                            pAction, "CONVERT(SMALLDATETIME, '" & Now.Date & "', 103)", vpStaffId, GetDsValue(pDsDetail, "Rev_No", I), IIf(vppPayvUpdateAddchargeTrnsType = "" Or vppPayvUpdateAddchargeTrnsType = "COST", "COST", "SUPP")) '"COST" ST201211-000029 WZ
                    Case "STCK"
                        Dim avgCost As Decimal = cls14Stock.m14Stock_AvgCost(GetDsValue(pDsDetail, "Reftype", I))
                        Call cls14Stock.m14Stock_APIN(pDsHeader.Tables(0).Rows(0), .Tables(0).Rows(I), pAction)
                        Call cls14Stock.m14Stock_UpdateStockCostTrans("APIN", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "SalesDate"), GetDsValue(pDsDetail, "Reftype", I), avgCost, pAction)
                    Case "RICS"
                        Select Case pAction
                            Case "U"
                                Call cls21Hire.m21CostType_APIN(pDsHeader, pDsDetail, pAction, I)
                            Case "R"
                                Call cls21Hire.m21CostType_APIN(pDsHeader, pDsDetail, pAction, I)
                        End Select
                    Case "RIPC" '
                        Select Case pAction
                            Case "U"
                                Call cls21Hire.m21PurchaseCostRentalItem_APIN(pDsHeader, pDsDetail, pAction, I, "APIN")
                                Call cls21Hire.m21PurchaseCostAssetAccountInfo_APIN(pDsHeader, pDsDetail, pAction, I, "APIN")
                            Case "R"
                                Call cls21Hire.m21PurchaseCostRentalItem_APIN(pDsHeader, pDsDetail, pAction, I, "APIN")
                                Call cls21Hire.m21PurchaseCostAssetAccountInfo_APIN(pDsHeader, pDsDetail, pAction, I, "APIN")
                        End Select
                    Case "CONT"
                        Call cls03ContraMaster.ContraModule_Update(pDsHeader, pDsDetail, I, pAction, "APIN")
                    Case "DEPO"
                        Call cls02Deposit.m02DepositTrans_DEPO_Update(pAction, GetDsValue(pDsDetail, "RefType", I), "APIN", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "SalesDate"), GetDsValue(pDsDetail, "Description", I), 0, 0, Val(GetDsValue(pDsDetail, "AppliedBase", I)), Val(GetDsValue(pDsDetail, "AppliedOriginal", I)), GetDsValue(pDsDetail, "Currency", I), Val(GetDsValue(pDsDetail, "Code", I)))
                    Case "HPAA"
                        Call cls05HP.m05Amortization_UpdateTrans(pAction, "APIN", GetDsValue(pDsDetail, "RefType", I), "HPAA", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "SalesDate"), Val(GetDsValue(pDsDetail, "UnitOriginal", I)), 0)
                        If pAction = "R" Then
                            Call cls05HP.m05Amortization_ReverseAP(GetDsValue(pDsHeader, "VoucherNumber"))
                        End If
                    Case "HPAF"
                        Call cls05HP.m05Amortization_UpdateTrans(pAction, "APIN", GetDsValue(pDsDetail, "RefType", I), "HPAF", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "SalesDate"), Val(GetDsValue(pDsDetail, "UnitOriginal", I)), 0)
                        If pAction = "R" Then
                            Call cls05HP.m05Amortization_ReverseAP(GetDsValue(pDsHeader, "VoucherNumber"))
                        End If
                    Case "HPAL"
                        Call cls05HP.m05Amortization_UpdateTrans(pAction, "APIN", GetDsValue(pDsDetail, "RefType", I), "HPAL", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "SalesDate"), Val(GetDsValue(pDsDetail, "UnitOriginal", I)), 0)
                        If pAction = "R" Then
                            Call cls05HP.m05Amortization_ReverseAP(GetDsValue(pDsHeader, "VoucherNumber"))
                        End If
                    Case "HPCM"
                        Call cls05HP.VHP01_HPLNREL01_UPDATE(pAction, GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "SUBCODE", I), "PAYV", GetDsValue(pDsDetail, "subtype", I), GetDsValue(pDsDetail, "VoucherNumber", I), CDate(GetDsValue(pDsHeader, "SalesDate")), Val(GetDsValue(pDsDetail, "ValueBase", I)),
                                                            GetDsValue(pDsDetail, "GST", I), Val(GetDsValue(pDsDetail, "GSTRATE", I)), Val(GetDsValue(pDsDetail, "GstBase", I)), Val(GetDsValue(pDsDetail, "AppliedBase", I)), GetDsValue(pDsDetail, "Description", I), GetDsValue(pDsDetail, "ItemSubCode", I))
                        If GetDsValue(pDsDetail, "ItemCode", I) <> "" Then
                            Dim dsCostType As New DataSet
                            dsCostType = cls00Connection.getDataSetZW88("select * from HPCTYP88 where type='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "ItemCode", I)) & "'")
                            If RowCount(dsCostType) > 0 Then
                                Call cls02Payv.pCalnUpdateCommBasedOnSubClass(GetDsValue(dsCostType, "SubClass"), GetDsValue(pDsDetail, "RefType", I))
                            End If
                            dsCostType.Clear()
                            dsCostType.Dispose()
                        End If
                    Case "PPMS"
                        Select Case pAction.ToUpper
                            Case "U"
                                Call cls02Prepayment.PrePaymentTrans_Insert(GetDsValue(pDsDetail, "ItemCode", I), "APIN", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "SalesDate"), Val(GetDsValue(pDsDetail, "ValueBase", I)), 0, 0, GetDsValue(pDsDetail, "Description", I))
                                Call cls02Prepayment.PrePayment_CalBalance(GetDsValue(pDsDetail, "ItemCode", I))
                                Call cls02Prepayment.Prepayment_UpdateSTToS(GetDsValue(pDsDetail, "ItemCode", I))

                            Case "R"
                                cls00Connection.UpdateData("delete from  m02PrepaymentTrans where PrePaymentID=N'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "ItemCode", I)) & "' and DocType='APIN' and DocRef=N'" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "VoucherNumber")) & "' ")
                                Call cls02Prepayment.PrePayment_CalBalance(GetDsValue(pDsDetail, "ItemCode", I))
                                Call cls02Prepayment.Prepayment_UpdateSTToS(GetDsValue(pDsDetail, "ItemCode", I))

                        End Select
                    Case "PPMT"
                        Select Case pAction.ToUpper
                            Case "U"
                                Call cls02Prepayment.PrePaymentTrans_Insert(GetDsValue(pDsDetail, "ItemCode", I), "APIN", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "SalesDate"), Val(GetDsValue(pDsDetail, "ValueBase", I)), 0, 0, GetDsValue(pDsDetail, "Description", I))
                                Call cls02Prepayment.PrePayment_CalBalance(GetDsValue(pDsDetail, "ItemCode", I))
                                Call cls02Prepayment.Prepayment_UpdatePTStatus(GetDsValue(pDsDetail, "ItemCode", I))
                            Case "R"
                                cls00Connection.UpdateData("delete from  m02PrepaymentTrans where PrePaymentID=N'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "ItemCode", I)) & "' and DocType='APIN' and DocRef=N'" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "VoucherNumber")) & "' ")
                                Call cls02Prepayment.PrePayment_CalBalance(GetDsValue(pDsDetail, "ItemCode", I))
                                Call cls02Prepayment.Prepayment_UpdatePTStatus(GetDsValue(pDsDetail, "ItemCode", I))
                        End Select
                    Case "HPIN", "HPLN"
                        Call m02Payable_UpdateHPIN(pAction, GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "VoucherNumber", I))
                        Call cls05HP.VHP01_HPLNREL01_UPDATE(pAction, GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "SUBCODE", I), "APIN", GetDsValue(pDsDetail, "subtype", I), GetDsValue(pDsDetail, "VoucherNumber", I), CDate(GetDsValue(pDsHeader, "SalesDate")), Val(GetDsValue(pDsDetail, "ValueBase", I)),
                                                            GetDsValue(pDsDetail, "GST", I), Val(GetDsValue(pDsDetail, "GSTRATE", I)), Val(GetDsValue(pDsDetail, "GstBase", I)), Val(GetDsValue(pDsDetail, "AppliedBase", I)), GetDsValue(pDsDetail, "Description", I), GetDsValue(pDsDetail, "ItemCode", I))
                    Case "ASST"
                        cls09Asset.m09AssetAccountInfo_UpdateAPIN(pDsHeader, pDsDetail, pAction, I)
                    Case "ASAC"
                        Select Case pAction
                            Case "U"
                                Call cls21Hire.m21CostType_ASAC(pDsHeader, pDsDetail, pAction, I)
                            Case "R"
                                Call cls21Hire.m21CostType_ASAC(pDsHeader, pDsDetail, pAction, I)
                        End Select

                    Case "FLIN", "FLOT"     '   GetDsValue(pDsHeader, "Cheque")  GetDsValue(pDsHeader, "PaymentToAcc"),CDate(GetDsValue(pDsHeader, "PaymentDate"))      GetDsValue(pDsDetail, "Ext")
                        Dim salesDate As Date = Date.MinValue
                        If IsDate(GetDsValue(pDsHeader, "OperationDate")) Then
                            salesDate = CDate(GetDsValue(pDsHeader, "OperationDate"))
                        Else salesDate = CDate(GetDsValue(pDsHeader, "SalesDate"))
                        End If

                        Call cls05FT.VHP01_HPFLTS01_UPDATE(GetDsValue(pDsDetail, "RefType", I), "P", GetDsValue(pDsDetail, "VoucherNumber", I),
                               salesDate, GetDsValue(pDsHeader, "CalendarPeriod"), Val(GetDsValue(pDsDetail, "ValueBase", I)), Val(GetDsValue(pDsDetail, "GSTBase", I)),
                                 "", CDate(GetDsValue(pDsHeader, "DueDate")), Left(GetDsValue(pDsDetail, "Description", I), 500),
                                "ZA", pAction, "APIN", IIf(IsDate(GetDsValue(pDsHeader, "EntryDate")) = False, salesDate,
                                GetDsValue(pDsHeader, "EntryDate")), GetDsValue(pDsDetail, "subcode", I) & "", GetDsValue(pDsDetail, "ItemCode", I) & "",
                                GetDsValue(pDsDetail, "ITEMSUBCODE", I) & "", GetDsValue(pDsHeader, "CustCode"), "", "",
                       GetDsValue(pDsDetail, "RefDoc", I), GetDsValue(pDsDetail, "FlrTransDateFrom", I), GetDsValue(pDsDetail, "FlrTransDateTo", I))


                        Call cls05FT.HPFLOT01_UPDATE(pAction, pDsHeader, pDsDetail, I, "APIN")

                        If GetDsValue(pDsDetail, "SUBCODE", I) = "FLOT" Then Call cls05FT.pRecalculateFlOT_By_SubClass(GetDsValue(pDsDetail, "RefType", I))
                        If GetDsValue(pDsDetail, "SUBCODE", I) = "FLIN" Then Call cls05FT.pRecalculateFlIN_By_SubClass(GetDsValue(pDsDetail, "RefType", I))
                        If GetDsValue(pDsDetail, "SUBCODE", I) = "FLIN" Then Call cls05FT.FLIN_EXT(GetDsValue(pDsDetail, "RefType", I))
                        If GetDsValue(pDsDetail, "SUBCODE", I) = "FLIN" Then Call cls05VT.UpdateFloorStockDate(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "FlrTransDateFrom", I), GetDsValue(pDsDetail, "FlrTransDateTo", I)) '[jiancheng] 20130403 ST201304-016
                        If GetDsValue(pDsDetail, "SUBCODE", I) = "FLIN" Then Call cls05FT.UpdateFloorStockInterest(GetDsValue(pDsDetail, "RefType", I))  '[terence] 20170915 ST201304-061
                    Case "HPDL"
                        If pAction = "U" Then
                            cls00Connection.UpdateDataZW("UPDATE HPMAST01 Set DelCommVoucherNumber = '" & GetDsValue(pDsDetail, "VoucherNumber", I) & "' Where HP_AC = '" & GetDsValue(pDsDetail, "RefType", I) & "'")
                            cls00Connection.UpdateDataZW("UPDATE HPMast_Ex01 Set DelComDue =" & Val(GetDsValue(pDsDetail, "AppliedBase", I)) & " Where HP_AC = '" & GetDsValue(pDsDetail, "RefType", I) & "'")
                        ElseIf pAction = "R" Then
                            cls00Connection.UpdateDataZW("UPDATE HPMAST01 Set DelCommVoucherNumber = '' Where HP_AC = '" & GetDsValue(pDsDetail, "RefType", I) & "'")
                            cls00Connection.UpdateDataZW("UPDATE HPMast_Ex01 Set DelComDue = 0 Where HP_AC = '" & GetDsValue(pDsDetail, "RefType", I) & "'")
                        End If
                    Case "HPAG"
                        Dim CostCode = GetDsValue(pDsDetail, "CostCode", I)
                        If CostCode = "LOAN-DISBURSE" Then
                            Dim PaidAmt = Format2Value(GetDsValue(pDsDetail, "AppliedBase", I))
                            Dim PaidDate = Now.ToString("yyyy-MM-dd")
                            If IsDate(GetDsValue(pDsHeader, "SalesDate")) Then
                                PaidDate = CDate(GetDsValue(pDsHeader, "SalesDate")).ToString("yyyy-MM-dd")
                            End If
                            Dim Hp_Ac = GetDsValue(pDsDetail, "RefType", I)
                            cls00Connection.UpdateDataZW("update HPAGMAST01 set LoanPaidDate='" & PaidDate & "', LoanAmtPaid='" & PaidAmt & "' Where HP_AC='" & Hp_Ac & "'")
                        End If
                    Case "AGFN", "AGDL", "AGSL"
                        Call cls05HAG.VHP01_HPAGTran01_UPDATE(GetDsValue(pDsDetail, "RefType", I), "P", GetDsValue(pDsDetail, "VoucherNumber", I), CDate(GetDsValue(pDsHeader, "SalesDate")), Val(GetDsValue(pDsDetail, "ValueBase", I)),
                                                                Val(GetDsValue(pDsDetail, "GSTBase", I)), "APIN", CDate(GetDsValue(pDsHeader, "SalesDate")), Left(GetDsValue(pDsDetail, "Description", I), 500), "AP", pAction, GetDsValue(pDsDetail, "SUBCODE", I), IIf(IsDate(GetDsValue(pDsHeader, "EntryDate")) = False, CDate(GetDsValue(pDsHeader, "SalesDate")), GetDsValue(pDsHeader, "EntryDate")), GetDsValue(pDsDetail, "subcode", I) & "", GetDsValue(pDsDetail, "ItemCode", I) & "", GetDsValue(pDsDetail, "ITEMSUBCODE", I) & "", GetDsValue(pDsHeader, "CustCode"), GetDsValue(pDsHeader, "CustName"))
                        cls05HAG.pRecalculateHPAG_By_SubClass(GetDsValue(pDsDetail, "RefType", I))


                        If Val(GetDsValue(pDsDetail, "RefSQLID", I)) <> 0 Then
                            cls05HAG.HPAG_FINCODEALER_CommPaid(GetDsValue(pDsDetail, "RefSQLID", I))
                        End If

                        If pAction = "U" Then

                        ElseIf pAction = "R" Then

                        End If
                    Case "TLTR"
                        If pAction = "U" Then
                            Call cls02Tradeline.AP_TLTR_Update(GetDsValue(pDsDetail, "VoucherNumber", I), GetDsValue(pDsHeader, "DocuSubID"), CDate(GetDsValue(pDsHeader, "SalesDate")), Val(GetDsValue(pDsHeader, "Code")),
                                                               GetDsValue(pDsDetail, "LedgerCode", I), GetDsValue(pDsDetail, "SubLedgerCode", I), GetDsValue(pDsDetail, "Currency", I), Val(GetDsValue(pDsDetail, "ExchangeRate", I)), Val(GetDsValue(pDsDetail, "AppliedBase", I)),
                                                               Val(GetDsValue(pDsDetail, "AppliedOriginal", I)), GetDsValue(pDsHeader, "ContactType"), GetDsValue(pDsHeader, "CustCode"), GetDsValue(pDsHeader, "CustName"))
                        ElseIf pAction = "R" Then
                            Call cls02Tradeline.AP_TLTR_Reverse(GetDsValue(pDsDetail, "CostCode", I), GetDsValue(pDsDetail, "VoucherNumber", I), GetDsValue(pDsHeader, "DocuSubID"))
                        End If
                    Case "TLIF"
                        If pAction = "U" Then
                            Call cls02Tradeline.AP_TLIF_Update(GetDsValue(pDsDetail, "VoucherNumber", I), GetDsValue(pDsHeader, "DocuSubID"), CDate(GetDsValue(pDsHeader, "SalesDate")), Val(GetDsValue(pDsHeader, "Code")),
                                                               GetDsValue(pDsDetail, "LedgerCode", I), GetDsValue(pDsDetail, "SubLedgerCode", I), GetDsValue(pDsDetail, "Currency", I), Val(GetDsValue(pDsDetail, "ExchangeRate", I)), Val(GetDsValue(pDsDetail, "AppliedBase", I)),
                                                               Val(GetDsValue(pDsDetail, "AppliedOriginal", I)), GetDsValue(pDsHeader, "ContactType"), GetDsValue(pDsHeader, "CustCode"), GetDsValue(pDsHeader, "CustName"))
                        ElseIf pAction = "R" Then
                            Call cls02Tradeline.AP_TLIF_Reverse(GetDsValue(pDsDetail, "CostCode", I), GetDsValue(pDsDetail, "VoucherNumber", I), GetDsValue(pDsHeader, "DocuSubID"))
                        End If
                End Select

                If .Tables(0).Rows(I)!PoNumber.ToString <> "" Then
                    If pAction = "U" Then
                        'Update Payable Invoice -  Add    Po_ Quantity Bill
                        Call cls02Po.m02Po_QuantityBill(GetDsValue(pDsDetail, "PONumber", I), GetDsValue(pDsDetail, "RefType", I), Val(GetDsValue(pDsDetail, "Quantity", I)), , Val(GetDsValue(pDsDetail, "PoCode", I)), )
                    Else
                        'Reverse Payable Invoice - Reduce PO_ Quantity Bill
                        Call cls02Po.m02Po_QuantityBill(GetDsValue(pDsDetail, "PONumber", I), GetDsValue(pDsDetail, "RefType", I), -Val(GetDsValue(pDsDetail, "Quantity", I)), , Val(GetDsValue(pDsDetail, "PoCode", I)), )
                    End If
                End If

                'Commented By ragu One PO have many PR. We have total billed amount only. So we can not close the PR based PO Balance Total
                '**********
                Dim dsParameterPrNo As DataSet = New DataSet
                Dim dsParameterPObalAmt As DataSet = New DataSet
                dsParameterPrNo = cls00Connection.getDataSet("select Distinct(PrNo) from m02PoDet  where PoNumber = '" & GetDsValue(pDsDetail, "PONumber") & "'")
                For I = 0 To RowCount(dsParameterPrNo) - 1
                    dsParameterPObalAmt = cls00Connection.getDataSet("select BalanceOriginal,BillOriginal from m02Po  where PoNumber = '" & GetDsValue(pDsDetail, "PONumber") & "'", vpConnStr)
                    If RowCount(dsParameterPObalAmt) Then
                        cls00Connection.UpdateData("Update m02PurchaseRequisition SET BalanceOriginal='" & Val(GetDsValue(dsParameterPObalAmt, "BalanceOriginal")) & "' , BillOriginal='" & Val(GetDsValue(dsParameterPObalAmt, "BillOriginal")) & "' WHERE PRNumber = '" & GetDsValue(dsParameterPrNo, "PrNo") & "' ")
                    End If
                    dsParameterPObalAmt.Clear()
                Next
                dsParameterPrNo.Clear()
                dsParameterPObalAmt.Clear()
                '**********
            End With
        Catch ex As Exception
            MsgBox("<z02Payable.Update_APIN> " & ex.Message)
        End Try
    End Sub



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
                ' Clear Value if not gone thru COA Group Selection
                pGroupID = ""
                pGrpDetID = ""
                pGrpDetStr = ""
            End If
        Catch ex As Exception
            MsgBox("<z02Payable.m02PayableDet_SelectLedgerGroup> " & ex.Message)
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
            If cls00Connection.UpdateData(vSql, vpConnStr) = False Then Throw New Exception("Recalculate update error !")

            'Jrnv Detail
            vSql = "UPDATE m02Payable SET DebitBase = (SELECT SUM(A.DebitBase-A.CreditBase) FROM m02JrnvDet A, m02Jrnv B WHERE " &
                "A.VoucherNumber=B.VoucherNumber AND A.Sub = 'APIN' AND A.RefType = m02Payable.VoucherNumber AND " &
                "B.PostStatus = 'P' ) WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "' "
            If cls00Connection.UpdateData(vSql, vpConnStr) = False Then Throw New Exception("Recalculate update error !")

            vSql = "UPDATE m02Payable SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', DebitOriginal = (SELECT SUM(A.DebitOriginal-A.CreditOriginal) FROM m02JrnvDet A, m02Jrnv B WHERE " &
                "A.VoucherNumber=B.VoucherNumber AND A.Sub = 'APIN' AND A.RefType = m02Payable.VoucherNumber AND " &
                "B.PostStatus = 'P' ) WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "' "
            If cls00Connection.UpdateData(vSql, vpConnStr) = False Then Throw New Exception("Recalculate update error !")


            With vDs02Payable
                vDs02Payable = cls00Connection.getDataSet("SELECT * FROM m02Payable WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "'", vpConnStr)
                If vDs02Payable.Tables(0).Rows.Count > 0 Then
                    Dim dblPaymentBase As Double, dblPaymentOriginal As Double, dblDebitBase As Double, dblDebitOriginal As Double
                    dblPaymentBase = IIf(IsDBNull(vDs02Payable.Tables(0).Rows(0)!PaymentBase), 0, Val(cls00Regional.Nothing_toString(vDs02Payable.Tables(0).Rows(0)!PaymentBase)))
                    dblPaymentOriginal = IIf(IsDBNull(vDs02Payable.Tables(0).Rows(0)!PaymentOriginal), 0, Val(cls00Regional.Nothing_toString(vDs02Payable.Tables(0).Rows(0)!PaymentOriginal)))
                    dblDebitBase = IIf(IsDBNull(vDs02Payable.Tables(0).Rows(0)!DebitBase), 0, Val(cls00Regional.Nothing_toString(vDs02Payable.Tables(0).Rows(0)!DebitBase)))
                    dblDebitOriginal = IIf(IsDBNull(vDs02Payable.Tables(0).Rows(0)!DebitOriginal), 0, Val(cls00Regional.Nothing_toString(vDs02Payable.Tables(0).Rows(0)!DebitOriginal)))
                    Dim dblPaidBase As Double, dblPaidOriginal As Double, dblBalanceBase As Double, dblBalanceOriginal As Double
                    dblPaidBase = dblPaymentBase + dblDebitBase
                    dblPaidOriginal = dblPaymentOriginal + dblDebitOriginal

                    dblBalanceBase = Val(cls00Regional.Nothing_toString(vDs02Payable.Tables(0).Rows(0)!ValueBase)) + Val(cls00Regional.Nothing_toString(vDs02Payable.Tables(0).Rows(0)!GSTBase)) - dblDebitBase - dblPaymentBase ' - !ExchangePL
                    dblBalanceOriginal = Val(cls00Regional.Nothing_toString(vDs02Payable.Tables(0).Rows(0)!ValueOriginal)) + Val(cls00Regional.Nothing_toString(vDs02Payable.Tables(0).Rows(0)!GSTOriginal)) - dblDebitOriginal - dblPaymentOriginal
                    Dim dblAppliedBase As Double, dblAppliedOriginal As Double
                    dblAppliedBase = Val(cls00Regional.Nothing_toString(vDs02Payable.Tables(0).Rows(0)!ValueBase)) + Val(cls00Regional.Nothing_toString(vDs02Payable.Tables(0).Rows(0)!GSTBase))
                    dblAppliedOriginal = Val(cls00Regional.Nothing_toString(vDs02Payable.Tables(0).Rows(0)!ValueOriginal)) + Val(cls00Regional.Nothing_toString(vDs02Payable.Tables(0).Rows(0)!GSTOriginal))
                    Dim StrPaidStatus As String
                    If Format2Value(Format2Num(dblBalanceOriginal, 2)) = 0 Then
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
                    If cls00Connection.UpdateData(updatesql, vpConnStr) = False Then Throw New Exception("update m02Payable error!")
                End If
            End With
            vDs02Payable.Clear() : vDs02Payable.Dispose()
            ' Recalculate Project - Sub Contract module's Po Paid and Po Balance value
            If vpMod1201 And vpMod1209 Then ' Only when project and subcontract modules are enabled
                Call cls12Project.m12SubContract_Recal_PoPaid(vVoucherNumber)
            End If

        Catch ex As Exception
            Throw ex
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

    Public Function Payable_Exist_Sub_Armotization(ByVal vVoucherNumber As String, Optional ByVal vCompanyNo As String = "") As Boolean
        Try
            'Retrive for the company no connection info
            Dim vSqlConStr As String = ""
            If vCompanyNo <> "" Then
                vSqlConStr = cls00Connection.ZADataBase(vCompanyNo)
            End If
            'Use the current connection info
            If vSqlConStr = "" Then vSqlConStr = vpConnStr

            Dim vpDs02PayableSel As New DataSet
            Dim SqlString As String = "Select A.VoucherNumber from m02Payable A left outer join m02PayableDet B on A.VoucherNumber = B.VoucherNumber where A.VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "' " &
                " AND A.PostStatus <> 'V' and (B.SubCode = 'HPAF' or B.SubCode = 'HPAA' or B.SubCode = 'HPAL') "

            vpDs02PayableSel = cls00Connection.getDataSet(SqlString, vSqlConStr)

            If vpDs02PayableSel.Tables(0).Rows.Count <= 0 Then
                Payable_Exist_Sub_Armotization = False
            Else
                Payable_Exist_Sub_Armotization = True
            End If
            vpDs02PayableSel.Clear()
            vpDs02PayableSel.Dispose()
        Catch ex As Exception
            Throw ex
            Payable_Exist_Sub_Armotization = False
        End Try
    End Function

    Public Function Payable_Exist(ByVal vVoucherNumber As String, Optional ByVal vCompanyNo As String = "") As Boolean
        Try
            'Retrive for the company no connection info
            Dim vSqlConStr As String = ""
            If vCompanyNo <> "" Then
                vSqlConStr = cls00Connection.ZADataBase(vCompanyNo)
            End If
            'Use the current connection info
            If vSqlConStr = "" Then vSqlConStr = vpConnStr

            Dim vpDs02PayableSel As New DataSet
            vpDs02PayableSel = cls00Connection.getDataSet("SELECT * FROM m02Payable WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "' AND PostStatus <> 'V' ", vSqlConStr)

            If vpDs02PayableSel.Tables(0).Rows.Count <= 0 Then
                Payable_Exist = False
            Else
                Payable_Exist = True
            End If
            vpDs02PayableSel.Clear()
            vpDs02PayableSel.Dispose()
        Catch ex As Exception
            MsgBox("<z02Payable.Payable_Exist> " & ex.Message)
            Payable_Exist = False
        End Try
    End Function

    Function Payable_Balance_Exist(ByVal vVoucherNumber As String) As Boolean
        Try
            Dim vDs02PayableSel As New DataSet
            vDs02PayableSel = cls00Connection.getDataSet("SELECT * FROM m02Payable WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "' AND PostStatus <> 'V' AND BalanceBase <> 0", vpConnStr)
            If vDs02PayableSel.Tables(0).Rows.Count <= 0 Then
                Payable_Balance_Exist = False
            Else
                Payable_Balance_Exist = True
            End If
            vDs02PayableSel.Clear()
            vDs02PayableSel.Dispose()
        Catch ex As Exception
            MsgBox("<z02Payable.Payable_Balance_Exist> " & ex.Message)
            Payable_Balance_Exist = False
        End Try
    End Function

    Public Sub Payable_PeriodProcess_SP(ByVal pPeriod As String, Optional ByVal IsGlPeriod As String = "0")
        Try
            If pPeriod = "" Then Exit Sub
            Dim DicPara As New Dictionary(Of String, Object), EffectCount As Integer = 0
            DicPara.Add("VarChar#@AsPerPeriod", pPeriod)
            If IsGlPeriod = "1" Then
                EffectCount = cls00SPF.ExecuteProcCount("sp02_PayablePeriodProcess_GLPeriod", DicPara, vpConnStr)
            Else
                EffectCount = cls00SPF.ExecuteProcCount("sp02_PayablePeriodProcess_CalPeriod", DicPara, vpConnStr)
            End If

        Catch ex As Exception
            MsgBox("<z02Payable.Payable_PeriodProcess_SP> " & ex.Message)
        End Try
    End Sub

    Public Sub Payable_PeriodProcess(ByVal pPeriod As String)
        Dim strSql As String = ""

        strSql = "UPDATE m02Payable " &
            "SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', " &
            "PeriodPaid = (SELECT SUM(ValueBase+0) + SUM(GstBase+0) FROM m02PayvDet WHERE " &
            "SubCode = 'APIN' AND RefType = m02Payable.VoucherNumber AND " &
            "VoucherNumber IN (SELECT VoucherNumber from m02Payv WHERE PostStatus = 'P' AND CalendarPeriod <= '" & pPeriod & "')), " &
            "PeriodDebit = (SELECT SUM(DebitBase+0)-SUM(CreditBase+0) FROM m02JrnvDet WHERE " &
            "Sub = 'APIN' AND RefType = m02Payable.VoucherNumber AND " &
            "VoucherNumber IN (SELECT VoucherNumber from m02Jrnv WHERE PostStatus = 'P' AND CalendarPeriod <= '" & pPeriod & "')) "
        cls00Connection.UpdateData(strSql, vpConnStr)

        strSql = "UPDATE m02Payable SET PeriodPaid = 0 WHERE PeriodPaid IS NULL"
        cls00Connection.UpdateData(strSql, vpConnStr)

        strSql = "UPDATE m02Payable SET PeriodDebit = 0 WHERE PeriodDebit IS NULL"
        cls00Connection.UpdateData(strSql, vpConnStr)
    End Sub

    Public Sub Print_APIN(ByVal PVoucherNumber As String)
        Dim vDs02Payable As DataSet, vVoucherNumber As String

        vDs02Payable = cls00Connection.getDataSet("SELECT * FROM m02Payable WHERE VoucherNumber = '" & cls00Regional.String_Filter(PVoucherNumber) & "' ", vpConnStr)

        If RowCount(vDs02Payable) <= 0 Then Exit Sub
        If vpSec0207ViewPrice = False Then Exit Sub

        vVoucherNumber = GetDsValue(vDs02Payable, "VoucherNumber")
        vDs02Payable.Clear()
        vDs02Payable.Dispose()
        Try
            Dim strStatus As String = "", strReport As String

            strReport = "\02AP00.RPT"

            ' Initialize Table Logon Info for crystal report
            Call cls00Common.Report_Init(vpReportDocument, strReport)

            vpReportDocument.SetParameterValue("pVoucherNumber", vVoucherNumber)
            vpReportDocument.SetParameterValue("pGstRegNos", vppGstRegNos)

            Dim Printing As New F00REPORT
            Printing.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source
            Printing.ShowDialog() ' Print report in Crystal Report Viewer
            vpReportDocument.Close()
        Catch ex As Exception
            MsgBox("<f02Payable.btnPrint_Click> " & ex.Message)
        End Try
    End Sub

    Public Function pPayableHeader_InsertRecords(ByVal vVoucherNumber As String,
                                                                                    ByVal vCalendarPeriod As String,
                                                                                    ByVal vDocType As String,
                                                                                    ByVal vSalesDate As Date,
                                                                                    ByVal vDueDate As Date,
                                                                                    ByVal vDocPrefix As String,
                                                                                    ByVal vContactType As String,
                                                                                    ByVal vCustCode As String,
                                                                                    ByVal vCustName As String,
                                                                                    ByVal vTerms As String,
                                                                                    ByVal vTermsDay As Double,
                                                                                    ByVal vCustBranchCode As String,
                                                                                    ByVal vCustAttention As String,
                                                                                    ByVal vReferenceYour As String,
                                                                                    ByVal vReferenceOUR As String,
                                                                                    ByVal vConsignYN As String,
                                                                                    ByVal vExchangePL As Double,
                                                                                    ByVal vCurrency As String,
                                                                                    ByVal vExchangeRate As Double,
                                                                                    ByVal vCustContactCode As String,
                                                                                    ByVal vComments As String,
                                                                                    ByVal vStaffCode As String,
                                                                                    ByVal vSupportCode As String,
                                                                                    ByVal vLedgerCode As String,
                                                                                    ByVal vSubLedgerCode As String,
                                                                                    ByVal vSequenceJump As String,
                                                                                    ByVal vValueOriginal As Double,
                                                                                    ByVal vValueBase As Double,
                                                                                    ByVal vGstOriginal As Double,
                                                                                    ByVal vGstBase As Double,
                                                                                    ByVal vappliedOriginal As Double,
                                                                                    ByVal vappliedbase As Double,
                                                                                    ByVal vDebitOriginal As Double,
                                                                                    ByVal vDebitBase As Double,
                                                                                    ByVal vPaymentOriginal As Double,
                                                                                    ByVal vPaymentBase As Double,
                                                                                    ByVal vBalanceOriginal As Double,
                                                                                    ByVal vBalanceBase As Double,
                                                                                    ByVal vLEDGERNAME As String,
                                                                                    ByVal vSTAFFID As String,
                                                                                    ByVal vENTRYDATE As Date,
                                                                                    ByVal vGlPeriod As String,
                                                                                    ByVal vPaidStatus As String,
                                                                                    ByVal vSystemPrefix As Double,
                                                                                    ByVal vPaidOriginal As Double,
                                                                                    ByVal vPaidBase As Double,
                                                                                    ByVal vSequenceMax As Double,
                                                                                    ByVal vDefaultAddress As String,
                                                                                    ByVal vCustAddBlock As String,
                                                                                    ByVal vCustAddNos As String,
                                                                                    ByVal vCustAddFloor As String,
                                                                                    ByVal vCustAddUnit As String,
                                                                                    ByVal vCustAddBuilding As String,
                                                                                    ByVal vCustAddStreet As String,
                                                                                    ByVal vCustAddPostal As String,
                                                                                    ByVal vCustAddCity As String,
                                                                                    ByVal vCustAddState As String,
                                                                                    ByVal vCustAddCountry As String,
                                                                                    ByVal vCustTelephone As String,
                                                                                    ByVal vSource As String,
                                                                                    ByVal vSourceref As String,
                                                                                    ByVal vProject As String,
                                                                                    ByVal vCODE As String,
                                                                                    Optional ByVal vCustAddress1 As String = "",
                                                                                    Optional ByVal vDefaultContInfo As Boolean = True) As Boolean
        pPayableHeader_InsertRecords = False
        Dim strSql As String = "UPDATE m02Payable set " &
                                    " VoucherNumber =@txtVoucherNumber, " &
                                    " CalendarPeriod=@txtCalendarPeriod ," &
                                    " DocType =@txtDocType, " &
                                    " SalesDate=@txtSalesDate , " &
                                    " DueDate=@txtDueDate , " &
                                    " DocPrefix=@txtDocPrefix , " &
                                    " ContactType= @txtContactType , " &
                                    " CustCode=@txtCustCode , " &
                                    " CustName=@txtCustName , " &
                                    " Terms=@txtTerms , " &
                                    " TermsDay=@vTermsDay , " &
                                    " CustBranchCode=@txtCustBranchCode , " &
                                    " CustAttention=@txtCustAttention , " &
                                    " ReferenceYour =@txtReferenceYour, " &
                                    " ReferenceOUR =@txtReferenceOUR, " &
                                    " ConsignYN=@txtConsignYN , " &
                                    " ExchangePL=@txtExchangePL, " &
                                    " Currency=@txtCurrency , " &
                                    " ExchangeRate = @txtExchangeRate, " &
                                    " CustContactCode=@txtCustContactCode , " &
                                    " Comments =@txtComments, " &
                                    " StaffCode= @txtStaffCode , " &
                                    " SupportCode= @txtSupportCode , " &
                                    " LedgerCode = @txtLedgerCode, " &
                                    " SubLedgerCode =@txtSubLedgerCode, " &
                                    " SequenceJump=@txtSequenceJump , " &
                                    " ValueOriginal =@txtValueOriginal, " &
                                    " ValueBase = @txtValueBase, " &
                                    " GstOriginal= @txtGstOriginal , " &
                                    " GstBase =@txtGstBase, " &
                                    " appliedOriginal= @txtappliedOriginal , " &
                                    " appliedbase =@txtappliedbase, " &
                                    " DebitOriginal =@txtDebitOriginal, " &
                                    " DebitBase= @txtDebitBase , " &
                                    " PaymentOriginal =@txtPaymentOriginal, " &
                                    " PaymentBase= @txtPaymentBase , " &
                                    " BalanceOriginal=@txtBalanceOriginal , " &
                                    " BalanceBase =@txtBalanceBase, " &
                                    " LEDGERNAME =@lblledgername,  " &
                                    " STAFFID=@txtSTAFFID , " &
                                    " ENTRYDATE= @txtENTRYDATE , " &
                                    " GlPeriod =@txtGlPeriod, " &
                                    " PaidStatus =@vPaidStatus , " &
                                    " SystemPrefix= @vSystemPrefix, " &
                                    " PaidOriginal =@vPaidOriginal  , " &
                                    " PaidBase=@vPaidBase   , " &
                                    " SequenceMax =@vSequenceMax  ,  " &
                                    " CustAddress1=@vCustAddress1  , " &
                                    " CustAddBlock=@vCustAddBlock  , " &
                                    " CustAddNos=@vCustAddNos , " &
                                    " CustAddFloor=@vCustAddFloor  , " &
                                    " CustAddUnit=@vCustAddUnit    , " &
                                    " CustAddBuilding=@vCustAddBuilding   , " &
                                    " CustAddStreet = @vCustAddStreet  , " &
                                    " CustAddPostal =@vCustAddPostal   , " &
                                    " CustAddCity= @vCustAddCity  , " &
                                    " CustAddState =@vCustAddState   , " &
                                    " CustAddCountry=@vCustAddCountry    ,  " &
                                    " CustTelephone=@vCustTelephone    , " &
                                    " Source=@txtSource    , " &
                                    " Sourceref=@txtSourceref    , " &
                                    " Project=@vProject   , " &
                                    " PostStatus ='O'," &
                                    " WebCreateDeviceID = @txtWebCreateDeviceID, " &
                                    " WebCreateSource = @txtWebCreateSource, " &
                                    " CreateDeviceID = @txtCreateDeviceID, " &
                                    " CreateSource = @txtCreateSource, " &
                                    " FlowFrom = @txtFlowFrom, " &
                                    " FlowTo = @txtFlowTo, " &
                                    " EditSource = @txtEditSource, " &
                                    " LastEditDevice = @txtLastEditDevice, " &
                                    " WebFlowFrom = @txtWebFlowFrom, " &
                                    " WebFlowTo = @txtWebFlowTo, " &
                                    " WebEditSource = @txtWebEditSource, " &
                                    " WebLastEditDevice = @txtWebLastEditDevice, " &
                                    " GlStatus ='O'" &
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
            cmdSql.Parameters.Add(New SqlParameter("@txtCalendarPeriod", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDocType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDocPrefix", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtSalesDate", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@txtDueDate", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@txtContactType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtCustCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtCustName", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtTerms", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vTermsDay", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtCustBranchCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtCustAttention", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtReferenceYour", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtReferenceOUR", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtConsignYN", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtExchangePL", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtCurrency", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtExchangeRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtCustContactCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtComments", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtStaffCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtSupportCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtSubLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtSequenceJump", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtValueOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtValueBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtGstOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtGstBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtappliedOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtappliedbase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDebitOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDebitBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtPaymentOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtPaymentBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtBalanceOriginal", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtBalanceBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@lblledgername", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtSTAFFID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtENTRYDATE", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@txtGlPeriod", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vPaidStatus", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vSystemPrefix", SqlDbType.Bit))
            cmdSql.Parameters.Add(New SqlParameter("@vPaidOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vPaidBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vSequenceMax", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vCustAddress1", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vCustAddBlock", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vCustAddNos", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vCustAddFloor", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vCustAddUnit", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vCustAddBuilding", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vCustAddStreet", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vCustAddPostal", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vCustAddState", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vCustAddCity", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vCustAddCountry", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vCustTelephone", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtsource", SqlDbType.NVarChar)).Value = vSource
            cmdSql.Parameters.Add(New SqlParameter("@txtsourceref", SqlDbType.NVarChar)).Value = vSourceref
            cmdSql.Parameters.Add(New SqlParameter("@vProject", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@code", SqlDbType.Decimal))

            cmdSql.Parameters.Add(New SqlParameter("@txtCreateDeviceID", SqlDbType.NVarChar)).Value = Strings.Left(SystemInformation.ComputerName, 25)
            cmdSql.Parameters.Add(New SqlParameter("@txtCreateSource", SqlDbType.NVarChar)).Value = "ZS"
            cmdSql.Parameters.Add(New SqlParameter("@txtWebCreateDeviceID", SqlDbType.NVarChar)).Value = Strings.Left(SystemInformation.ComputerName, 25)
            cmdSql.Parameters.Add(New SqlParameter("@txtWebCreateSource", SqlDbType.NVarChar)).Value = "ZS"
            cmdSql.Parameters.Add(New SqlParameter("@txtFlowFrom", SqlDbType.NVarChar)).Value = "ZS"
            cmdSql.Parameters.Add(New SqlParameter("@txtFlowTo", SqlDbType.NVarChar)).Value = "ZS"
            cmdSql.Parameters.Add(New SqlParameter("@txtEditSource", SqlDbType.NVarChar)).Value = "ZS"
            cmdSql.Parameters.Add(New SqlParameter("@txtLastEditDevice", SqlDbType.NVarChar)).Value = Strings.Left(SystemInformation.ComputerName, 25)
            cmdSql.Parameters.Add(New SqlParameter("@txtWebFlowFrom", SqlDbType.NVarChar)).Value = "ZS"
            cmdSql.Parameters.Add(New SqlParameter("@txtWebFlowTo", SqlDbType.NVarChar)).Value = "ZS"
            cmdSql.Parameters.Add(New SqlParameter("@txtWebEditSource", SqlDbType.NVarChar)).Value = "ZS"
            cmdSql.Parameters.Add(New SqlParameter("@txtWebLastEditDevice", SqlDbType.NVarChar)).Value = Strings.Left(SystemInformation.ComputerName, 25)
            ' Set Parameter Values

            If vVoucherNumber = "" Then
                vVoucherNumber = cls00DocControl.DocControl_Add("SYS", 8, cls00Regional.Period_SetNow()) ' new records is sys so you need to update back new vouchermuber when you insert successful
            End If
            cmdSql.Parameters("@txtVoucherNumber").Value = vVoucherNumber

            If GSPostAccUsingManualDate Then
                vCalendarPeriod = cls00Regional.Period_Calendar(vSalesDate)
            Else
                If vCalendarPeriod = "" Then
                    If vppPeriodCurrent = "" Then
                        vCalendarPeriod = cls00Regional.Period_Calendar(vSalesDate)
                    Else
                        vCalendarPeriod = vppPeriodCurrent
                    End If
                End If
            End If

            cmdSql.Parameters("@txtCalendarPeriod").Value = vCalendarPeriod
            cmdSql.Parameters("@txtDocType").Value = IIf(vDocType = "", "APIN", vDocType)
            cmdSql.Parameters("@txtDocPrefix").Value = IIf(vDocPrefix = "", "AP", vDocPrefix)
            cmdSql.Parameters("@txtSalesDate").Value = IIf(IsDate(vSalesDate), vSalesDate, Format(Now(), "dd/MM/yyyy"))
            cmdSql.Parameters("@txtDueDate").Value = IIf(IsDate(vDueDate), vDueDate, Format(Now(), "dd/MM/yyyy"))
            cmdSql.Parameters("@txtContactType").Value = vContactType
            cmdSql.Parameters("@txtCustCode").Value = vCustCode
            cmdSql.Parameters("@txtCustName").Value = vCustName
            cmdSql.Parameters("@txtTerms").Value = vTerms
            cmdSql.Parameters("@vTermsDay").Value = Val(vTermsDay)
            cmdSql.Parameters("@txtCustBranchCode").Value = IIf(vCustBranchCode = "", cls03Staff.Staff_getBranch(vpStaffId), vCustBranchCode)
            cmdSql.Parameters("@txtCustAttention").Value = vCustAttention
            cmdSql.Parameters("@txtReferenceYour").Value = vReferenceYour
            cmdSql.Parameters("@txtReferenceOUR").Value = vReferenceOUR
            cmdSql.Parameters("@txtConsignYN").Value = IIf(vConsignYN = "", "N", vConsignYN)
            cmdSql.Parameters("@txtExchangePL").Value = Val(vExchangePL)
            cmdSql.Parameters("@txtCurrency").Value = IIf(vCurrency = "", vppCurrAp, vCurrency)
            cmdSql.Parameters("@txtExchangeRate").Value = IIf(Val(vExchangeRate) = 0, 1, Val(vExchangeRate))
            cmdSql.Parameters("@txtCustContactCode").Value = vCustContactCode
            cmdSql.Parameters("@txtComments").Value = vComments
            cmdSql.Parameters("@txtStaffCode").Value = vStaffCode
            cmdSql.Parameters("@txtSupportCode").Value = vSupportCode
            cmdSql.Parameters("@txtLedgerCode").Value = IIf(vLedgerCode = "", vppLedgerAp, vLedgerCode)
            If vSubLedgerCode = "" Then
                vSubLedgerCode = vppSubLedgerAP
                If vppLedgerApDepton = "Y" Then
                    vSubLedgerCode = cls03Staff.Staff_getDeptSubledger(vpStaffId)
                End If
            End If
            cmdSql.Parameters("@txtSubLedgerCode").Value = vSubLedgerCode

            cmdSql.Parameters("@txtSequenceJump").Value = IIf(vSequenceJump = "", 10, vSequenceJump)
            cmdSql.Parameters("@txtValueOriginal").Value = Val(vValueOriginal)
            cmdSql.Parameters("@txtValueBase").Value = Val(vValueBase)
            cmdSql.Parameters("@txtGstOriginal").Value = Val(vGstOriginal)
            cmdSql.Parameters("@txtGstBase").Value = Val(vGstBase)
            cmdSql.Parameters("@txtappliedOriginal").Value = Val(vappliedOriginal)
            cmdSql.Parameters("@txtappliedbase").Value = Val(vappliedbase)
            cmdSql.Parameters("@txtDebitOriginal").Value = Val(vDebitOriginal)
            cmdSql.Parameters("@txtDebitBase").Value = Val(vDebitBase)
            cmdSql.Parameters("@txtPaymentOriginal").Value = Val(vPaymentOriginal)
            cmdSql.Parameters("@txtPaymentBase").Value = Val(vPaymentBase)
            cmdSql.Parameters("@txtBalanceOriginal").Value = Val(vBalanceOriginal)
            cmdSql.Parameters("@txtBalanceBase").Value = Val(vBalanceBase)
            cmdSql.Parameters("@lblledgername").Value = cls02GL.COA_LedgerName(vLedgerCode, vSubLedgerCode)
            cmdSql.Parameters("@txtSTAFFID").Value = vSTAFFID
            cmdSql.Parameters("@txtENTRYDATE").Value = Now
            cmdSql.Parameters("@txtGlPeriod").Value = cls00Regional.Period_Accounting(vCalendarPeriod)
            cmdSql.Parameters("@vPaidStatus").Value = IIf(vPaidStatus = "", "N", vPaidStatus)
            cmdSql.Parameters("@vSystemPrefix").Value = vSystemPrefix
            cmdSql.Parameters("@vPaidOriginal").Value = Val(vPaidOriginal)
            cmdSql.Parameters("@vPaidBase").Value = Val(vPaidBase)
            cmdSql.Parameters("@vProject").Value = vProject
            cmdSql.Parameters("@vSequenceMax").Value = Val(vSequenceMax)


            If vDefaultContInfo Then
                Dim DSCONTACT As New DataSet
                Select Case UCase(vContactType)
                    Case "COMPANY"
                        DSCONTACT = cls00Connection.getDataSet("SELECT * FROM M03COMPANY WHERE ID='" & cls00Regional.String_Filter(vCustCode) & "'")
                        If vDefaultAddress = "Y" Then
                            vCustAddBlock = GetDsValue(DSCONTACT, "BillBlock")
                            vCustAddNos = GetDsValue(DSCONTACT, "BillNos")
                            vCustAddFloor = GetDsValue(DSCONTACT, "BillFloor")
                            vCustAddUnit = GetDsValue(DSCONTACT, "BillUnit")
                            vCustAddBuilding = GetDsValue(DSCONTACT, "BILLBUILDING")
                            vCustAddStreet = GetDsValue(DSCONTACT, "BILLSTREET")
                            vCustAddPostal = GetDsValue(DSCONTACT, "BILLPOSTAL")
                            vCustAddState = GetDsValue(DSCONTACT, "BillState")
                            vCustAddCity = GetDsValue(DSCONTACT, "BILLCITY")
                            vCustAddCountry = GetDsValue(DSCONTACT, "BILLCOUNTRY")
                            vCustTelephone = GetDsValue(DSCONTACT, "Telephone")
                        End If
                    Case "PERSON"
                        DSCONTACT = cls00Connection.getDataSet("SELECT * FROM M03PERSON WHERE ID='" & cls00Regional.String_Filter(vCustCode) & "'")
                        If vDefaultAddress = "Y" Then
                            vCustAddBlock = GetDsValue(DSCONTACT, "AddBlock")
                            vCustAddNos = GetDsValue(DSCONTACT, "AddNos")
                            vCustAddFloor = GetDsValue(DSCONTACT, "AddFloor")
                            vCustAddUnit = GetDsValue(DSCONTACT, "AddUnit")
                            vCustAddBuilding = GetDsValue(DSCONTACT, "ADDBUILDING")
                            vCustAddStreet = GetDsValue(DSCONTACT, "ADDSTREET")
                            vCustAddPostal = GetDsValue(DSCONTACT, "ADDPOSTAL")
                            vCustAddState = GetDsValue(DSCONTACT, "AddState")
                            vCustAddCity = GetDsValue(DSCONTACT, "ADDCITY")
                            vCustAddCountry = GetDsValue(DSCONTACT, "ADDCOUNTRY")
                            vCustTelephone = GetDsValue(DSCONTACT, "TelMobile")
                        End If
                End Select
            End If

            cmdSql.Parameters("@vCustAddress1").Value = vCustAddress1
            cmdSql.Parameters("@vCustAddBlock").Value = vCustAddBlock
            cmdSql.Parameters("@vCustAddNos").Value = vCustAddNos
            cmdSql.Parameters("@vCustAddFloor").Value = vCustAddFloor
            cmdSql.Parameters("@vCustAddUnit").Value = vCustAddUnit
            cmdSql.Parameters("@vCustAddBuilding").Value = vCustAddBuilding
            cmdSql.Parameters("@vCustAddStreet").Value = vCustAddStreet
            cmdSql.Parameters("@vCustAddPostal").Value = vCustAddPostal
            cmdSql.Parameters("@vCustAddState").Value = vCustAddState
            cmdSql.Parameters("@vCustAddCity").Value = vCustAddCity
            cmdSql.Parameters("@vCustAddCountry").Value = vCustAddCountry
            cmdSql.Parameters("@vCustTelephone").Value = vCustTelephone
            cmdSql.Parameters("@code").Value = Val(vCODE)

            ' Execute Query
            cmdSql.ExecuteNonQuery()

            pPayableHeader_InsertRecords = True

            ' Close Connection 
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        Catch ex As Exception
            MsgBox("<f02PayableEdit.pAddRecord> " & ex.Message)
        End Try
    End Function

    Public Function pPayableDetails_InsertRecords(ByVal DVoucherNumber As String,
                                                  ByVal DRefDoc As String,
                                                  ByVal DSourceRefSql As String,
                                                                                ByVal DSequence As String,
                                                                                ByVal DSubCode As String,
                                                                                ByVal DLedgerCode As String,
                                                                                ByVal DSubLedgerCode As String,
                                                                                ByVal DRefType As String,
                                                                                ByVal DGst As String,
                                                                                ByVal DGstRate As Double,
                                                                                ByVal DExchangeRate As Double,
                                                                                ByVal DOriginalCurrency As String,
                                                                                ByVal DQuantity As Double,
                                                                                ByVal DUnitMs As String,
                                                                                ByVal DUnitOriginal As Double,
                                                                                ByVal DUnitBase As Double,
                                                                                ByVal DDiscP As Double,
                                                                                ByVal DTaxBase As Double,
                                                                                ByVal DGstOriginal As Double,
                                                                                ByVal DGstBase As Double,
                                                                                ByVal DValueOriginal As Double,
                                                                                ByVal DValueBase As Double,
                                                                                ByVal DAppliedOriginal As Double,
                                                                                ByVal DAppliedBase As Double,
                                                                                ByVal DDescription As String,
                                                                                ByVal DComments As String,
                                                                                ByVal DGroupID As String,
                                                                                ByVal DDetailID As String,
                                                                                ByVal DGrpDetStr As String,
                                                                                ByVal DMainRefCode As String,
                                                                                ByVal DCOSTCODE As String,
                                                                                ByVal DItemCode As String,
                                                                                ByVal DDepartment As String,
                                                                                ByVal DSubTaxCode As String,
                                                                                ByVal DsubUnitOriginal As Double,
                                                                                ByVal DsubValueOriginal As Double,
                                                                                ByVal DSubGSTOriginal As Double,
                                                                                ByVal DSubUnitBase As Double,
                                                                                ByVal DsubValueBase As Double,
                                                                                ByVal DsubGSTBase As Double,
                                                                                ByVal DsubTaxBase As Double,
                                                                                ByVal DsubGstRate As Double,
                                                                                ByVal DSubType As String,
                                                                                ByVal DSubContractID As String,
                                                                                ByVal DProspectID As String,
                                                                                ByVal DJobOrder As String,
                                                                                ByVal DPoNumber As String,
                                                                                ByVal PoCode As String,
                                                                                ByVal STAFFID As String,
                                                                                ByVal ENTRYDATE As Date,
                                                                                ByVal LastAddEdit As Date,
                                                                                ByVal LastAddEditStaff As String,
                                                                                ByVal DLedgerName As String,
                                                                                ByVal DItemSubCode As String,
                                                                                ByVal DCode As Double,
                                                                                ByVal OGst_Amt As Double,
                                                                                ByVal Gst_Amt As Double) As Boolean
        pPayableDetails_InsertRecords = False
        If DVoucherNumber = "" Then Exit Function
        Dim conn As New SqlConnection(vpConnStr)
        Try
            Dim strSql As String = " UPDATE m02PayableDet SET " &
                                    " VoucherNumber =@txtDVoucherNumber, " &
                                    " Sequence =@txtDSequence," &
                                    " SubCode=@txtDSubCode," &
                                    " LedgerCode=@txtDLedgerCode , " &
                                    " SubLedgerCode=@txtDSubLedgerCode , " &
                                    " RefType =@txtDRefType, " &
                                    " Gst=@txtDGst , " &
                                    " GstRate=@txtDGstRate , " &
                                    " ExchangeRate=@txtDExchangeRate , " &
                                    " Currency=@txtDOriginalCurrency , " &
                                    " Quantity=@txtDQuantity , " &
                                    " UnitMs =@txtDUnitMs, " &
                                    " UnitOriginal=@txtDUnitOriginal , " &
                                    " UnitBase=@txtDUnitBase , " &
                                    " DiscP=@txtDDiscP , " &
                                    " TaxBase =@txtDTaxBase, " &
                                    " GstOriginal=@txtDGstOriginal , " &
                                    " GstBase=@txtDGstBase , " &
                                    " ValueOriginal=@txtDValueOriginal , " &
                                    " ValueBase =@txtDValueBase, " &
                                    " AppliedOriginal =@txtDAppliedOriginal, " &
                                    " AppliedBase=@txtDAppliedBase , " &
                                    " Description =@txtDDescription, " &
                                    " Comments =@txtDComments ," &
                                    " GroupId=@vDGroupID  ," &
                                    " DetailID=@vDDetailID ," &
                                    " GrpDetName=@vDGrpDetStr  ," &
                                    " MainRefCode =@vDMainRefCode  ," &
                                    " CostCode =@txtDCOSTCODE  ," &
                                    " ItemCode =@txtDItemCode  ," &
                                    " SubTaxCode =@vDSubTaxCode  ," &
                                    " subUnitOriginal =@vDsubUnitOriginal  ," &
                                    " subValueOriginal =@vDsubValueOriginal  ," &
                                    " SubGSTOriginal  =@vDSubGSTOriginal   ," &
                                    " SubUnitBase  =@vDSubUnitBase   ," &
                                    " subValueBase  =@vDsubValueBase   ," &
                                    " subTaxBase  =@vDsubTaxBase   ," &
                                    " subGSTBase  =@vDsubGSTBase   ," &
                                    " subGstRate  =@vDSubGstRate   ," &
                                    " SubType  =@txtDSubType   ," &
                                    " Department =@txtDDepartment  ," &
                                    " SubContractID  =@txtDSubContractID   ," &
                                    " ProspectID  =@txtDProspectID   ," &
                                    " JobOrder  =@txtDJobOrder   ," &
                                    " PoNumber  =@lblDPoNumber   ," &
                                    " PoCode  =@lblPoCode   ," &
                                    " STAFFID  =@vSTAFFID   ," &
                                    " ENTRYDATE  =@vENTRYDATE   ," &
                                    " LastAddEdit  =@vLastAddEdit   ," &
                                    " LastAddEditStaff  =@vLastAddEditStaff   ," &
                                    " LedgerName  =@txtDLedgerName , " &
                                    " WebCreateDeviceID = @txtWebCreateDeviceID, " &
                                    " WebCreateSource = @txtWebCreateSource, " &
                                    " CreateDeviceID = @txtCreateDeviceID, " &
                                    " CreateSource = @txtCreateSource, " &
                                    " FlowFrom = @txtFlowFrom, " &
                                    " FlowTo = @txtFlowTo, " &
                                    " EditSource = @txtEditSource, " &
                                    " LastEditDevice = @txtLastEditDevice, " &
                                    " WebFlowFrom = @txtWebFlowFrom, " &
                                    " WebFlowTo = @txtWebFlowTo, " &
                                    " WebEditSource = @txtWebEditSource, " &
                                    " WebLastEditDevice = @txtWebLastEditDevice, " &
                                    " ItemSubCode  =@txtDItemSubCode, " &
                                    " RefDoc  =@DRefDoc, " &
                                    " SourceRefSql  =@DSourceRefSql " &
                                    " WHERE Code =@Code "
            ' Establish Connection
            conn.Open()

            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            ' Add Parameters
            cmdSql.Parameters.Add(New SqlParameter("@txtDVoucherNumber", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSequence", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDRefType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGst", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGstRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDExchangeRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDOriginalCurrency", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDQuantity", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDUnitMs", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDUnitOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDUnitBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDDiscP", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDTaxBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGstOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGstBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDValueOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDValueBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDAppliedOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDAppliedBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDDescription", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDComments", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vDGroupID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vDDetailID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vDGrpDetStr", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vDMainRefCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDCOSTCODE", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDItemCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDDepartment", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vDSubTaxCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubUnitOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubValueOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDSubGSTOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDSubUnitBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubValueBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubGSTBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubTaxBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubGstRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubContractID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDProspectID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDJobOrder", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@lblDPoNumber", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@lblPoCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDItemSubCode", SqlDbType.NVarChar))

            cmdSql.Parameters.Add(New SqlParameter("@vSTAFFID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vENTRYDATE", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@vLastAddEdit", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@vLastAddEditStaff", SqlDbType.NVarChar))

            cmdSql.Parameters.Add(New SqlParameter("@DRefDoc", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@DSourceRefSql", SqlDbType.Decimal))

            cmdSql.Parameters.Add(New SqlParameter("@txtDLedgerName", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal))

            cmdSql.Parameters.Add(New SqlParameter("@txtCreateDeviceID", SqlDbType.NVarChar)).Value = Strings.Left(SystemInformation.ComputerName, 25)
            cmdSql.Parameters.Add(New SqlParameter("@txtCreateSource", SqlDbType.NVarChar)).Value = "ZS"
            cmdSql.Parameters.Add(New SqlParameter("@txtWebCreateDeviceID", SqlDbType.NVarChar)).Value = Strings.Left(SystemInformation.ComputerName, 25)
            cmdSql.Parameters.Add(New SqlParameter("@txtWebCreateSource", SqlDbType.NVarChar)).Value = "ZS"
            cmdSql.Parameters.Add(New SqlParameter("@txtFlowFrom", SqlDbType.NVarChar)).Value = "ZS"
            cmdSql.Parameters.Add(New SqlParameter("@txtFlowTo", SqlDbType.NVarChar)).Value = "ZS"
            cmdSql.Parameters.Add(New SqlParameter("@txtEditSource", SqlDbType.NVarChar)).Value = "ZS"
            cmdSql.Parameters.Add(New SqlParameter("@txtLastEditDevice", SqlDbType.NVarChar)).Value = Strings.Left(SystemInformation.ComputerName, 25)
            cmdSql.Parameters.Add(New SqlParameter("@txtWebFlowFrom", SqlDbType.NVarChar)).Value = "ZS"
            cmdSql.Parameters.Add(New SqlParameter("@txtWebFlowTo", SqlDbType.NVarChar)).Value = "ZS"
            cmdSql.Parameters.Add(New SqlParameter("@txtWebEditSource", SqlDbType.NVarChar)).Value = "ZS"
            cmdSql.Parameters.Add(New SqlParameter("@txtWebLastEditDevice", SqlDbType.NVarChar)).Value = Strings.Left(SystemInformation.ComputerName, 25)
            ' Set Parameter 
            cmdSql.Parameters("@txtDVoucherNumber").Value = DVoucherNumber
            Dim DsHeader As New DataSet
            DsHeader = cls00Connection.getDataSet("select * from m02payable where vouchernumber='" & cls00Regional.String_Filter(DVoucherNumber) & "'")
            If DSequence = "" Then
                If pMaxSequence(DVoucherNumber) + Val(DsHeader.Tables(0).Rows(0)!SequenceJump.ToString) <= 999999 Then
                    DSequence = Format(pMaxSequence(DVoucherNumber) + Val(DsHeader.Tables(0).Rows(0)!SequenceJump.ToString), "000-000")
                Else
                    DSequence = Format(pMaxSequence(DVoucherNumber), "000-000")
                End If
            End If
            If DSequence = "" Then
                DSequence = "000-000"
            End If
            cmdSql.Parameters("@txtDSequence").Value = DSequence
            cmdSql.Parameters("@txtDSubCode").Value = DSubCode
            cmdSql.Parameters("@txtDLedgerCode").Value = DLedgerCode
            cmdSql.Parameters("@txtDSubLedgerCode").Value = DSubLedgerCode
            cmdSql.Parameters("@txtDRefType").Value = DRefType

            If DExchangeRate = 0 Then
                DExchangeRate = FormatNumber(CDbl(DsHeader.Tables(0).Rows(0)!ExchangeRate.ToString), 4)
            End If
            If DExchangeRate = 0 Then
                DExchangeRate = 1
            End If

            If DGst = "" Then
                'If vppGstRegNos = "" Then
                DGst = "NA"
                DGstRate = cls00GST.Gst_Rate(DGst)
            Else
                DGstRate = cls00GST.Gst_Rate(DGst)
            End If

            cls00Regional.ClearAllSearchItems()
            Call cls00GST.Gst_Exist(DGst)
            Dim lTaxBaseFactor As Double = 0
            If vpSearchItem5 <> "" Then
                lTaxBaseFactor = Format2Value(vpSearchItem5)
            End If


            If DQuantity = 0 Then
                DQuantity = 1
            End If

            'Calculate amount Function
            DUnitBase = cls00Regional.Number_Round(Val(DExchangeRate) * Val(DUnitOriginal), 4)
            DValueOriginal = cls00Regional.Number_Round(Val(DQuantity) * Val(DUnitOriginal) * (100 - Val(DDiscP)) / 100, 2)
            DValueBase = cls00Regional.Number_Round(Val(DQuantity) * Val(DUnitBase) * (100 - Val(DDiscP)) / 100, 2)
            DTaxBase = Val(DValueBase) * lTaxBaseFactor
            If DSubCode = "VEIP" And GSPostAccDoNotRecalGST Then
                DGstOriginal = DGstOriginal
                DGstBase = DGstBase
            Else
                Dim RecalGstO = (Format2Value(DValueOriginal) * lTaxBaseFactor) * (Format2Value(DGstRate) / 100)
                DGstOriginal = IIf(Math.Abs(DGstOriginal - RecalGstO) <= 0.05, DGstOriginal, RecalGstO)
                Dim RecalGstB = (Format2Value(DValueBase) * lTaxBaseFactor) * (Format2Value(DGstRate) / 100)
                DGstBase = IIf(Math.Abs(DGstBase - RecalGstB) <= 0.05, DGstBase, RecalGstB)
            End If
            DAppliedOriginal = Val(DValueOriginal) + Val(DGstOriginal)
            DAppliedBase = Val(DValueBase) + Val(DGstBase)

            If DTaxBase = 0 Then
                DTaxBase = Val(DValueBase) * lTaxBaseFactor
            End If
            If DTaxBase = 0 Then
                DTaxBase = Val(DGstBase) * 100 / (IIf(vppGstSrRate = 0, 5, vppGstSrRate))
            End If
            If DGst = "ME" And cls02Payable.PgetMIESexrate(DVoucherNumber) <> 0 Then
                DTaxBase = cls00Regional.Number_Round(Val(DValueOriginal) * Val(Val(cls02Payable.PgetMIESexrate(DVoucherNumber))), 2)
            End If

            cmdSql.Parameters("@txtDGst").Value = DGst
            cmdSql.Parameters("@txtDGstRate").Value = DGstRate
            cmdSql.Parameters("@txtDExchangeRate").Value = DExchangeRate
            If DOriginalCurrency = "" Then
                DOriginalCurrency = DsHeader.Tables(0).Rows(0)!Currency.ToString
            End If
            cmdSql.Parameters("@txtDOriginalCurrency").Value = DOriginalCurrency
            cmdSql.Parameters("@txtDQuantity").Value = DQuantity
            cmdSql.Parameters("@txtDUnitMs").Value = DUnitMs
            cmdSql.Parameters("@txtDUnitOriginal").Value = DUnitOriginal
            cmdSql.Parameters("@txtDUnitBase").Value = DUnitBase
            cmdSql.Parameters("@txtDDiscP").Value = DDiscP
            cmdSql.Parameters("@txtDTaxBase").Value = DTaxBase
            cmdSql.Parameters("@txtDGstOriginal").Value = DGstOriginal
            cmdSql.Parameters("@txtDGstBase").Value = DGstBase
            cmdSql.Parameters("@txtDValueOriginal").Value = DValueOriginal
            cmdSql.Parameters("@txtDValueBase").Value = DValueBase
            cmdSql.Parameters("@txtDAppliedOriginal").Value = DAppliedOriginal
            cmdSql.Parameters("@txtDAppliedBase").Value = DAppliedBase
            cmdSql.Parameters("@txtDDescription").Value = DDescription
            cmdSql.Parameters("@txtDComments").Value = DComments
            cmdSql.Parameters("@vDsubUnitOriginal").Value = DsubValueOriginal
            cmdSql.Parameters("@vDsubValueOriginal").Value = DsubValueOriginal
            cmdSql.Parameters("@vDSubGSTOriginal").Value = DSubGSTOriginal
            cmdSql.Parameters("@vDSubUnitBase").Value = DSubUnitBase
            cmdSql.Parameters("@vDsubValueBase").Value = DsubValueBase
            cmdSql.Parameters("@vDsubGSTBase").Value = DsubGSTBase
            cmdSql.Parameters("@vDsubTaxBase").Value = DsubTaxBase
            cmdSql.Parameters("@vDsubGstRate").Value = DsubGstRate
            cmdSql.Parameters("@vDGroupID").Value = DGroupID
            cmdSql.Parameters("@vDDetailID").Value = DDetailID
            cmdSql.Parameters("@vDGrpDetStr").Value = DGrpDetStr
            cmdSql.Parameters("@vDMainRefCode").Value = DMainRefCode
            cmdSql.Parameters("@txtDCOSTCODE").Value = DCOSTCODE
            cmdSql.Parameters("@txtDItemCode").Value = DItemCode
            cmdSql.Parameters("@txtDDepartment").Value = DDepartment
            cmdSql.Parameters("@vDSubTaxCode").Value = DSubTaxCode
            cmdSql.Parameters("@txtDSubType").Value = DSubType
            cmdSql.Parameters("@txtDSubContractID").Value = DSubContractID
            cmdSql.Parameters("@txtDProspectID").Value = DProspectID
            cmdSql.Parameters("@txtDJobOrder").Value = DJobOrder
            cmdSql.Parameters("@lblDPoNumber").Value = DPoNumber
            cmdSql.Parameters("@lblPoCode").Value = Val(PoCode)
            cmdSql.Parameters("@txtDItemSubCode").Value = DItemSubCode

            cmdSql.Parameters("@vSTAFFID").Value = cls00Regional.Nothing_toString(vpStaffId)
            cmdSql.Parameters("@vENTRYDATE").Value = Now
            cmdSql.Parameters("@vLastAddEdit").Value = Now
            cmdSql.Parameters("@vLastAddEditStaff").Value = cls00Regional.Nothing_toString(vpStaffId)
            cmdSql.Parameters("@txtDLedgerName").Value = cls02GL.COA_LedgerName(DLedgerCode, DSubLedgerCode)

            cmdSql.Parameters("@DRefDoc").Value = DRefDoc
            cmdSql.Parameters("@DSourceRefSql").Value = Format2Value(DSourceRefSql)

            cmdSql.Parameters("@Code").Value = DCode

            cls00Regional.ClearAllSearchItems()
            ' Execute Query
            cmdSql.ExecuteNonQuery()
            pPayableDetails_InsertRecords = True
        Catch ex As Exception
            MsgBox("<f02PayableEditDet.pSqlAddDetRecord> " & ex.Message)
        Finally
            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        End Try
    End Function

    Private Function pMaxSequence(ByVal pVoucherNumber As String) As Double
        Dim dsTemp As New DataSet
        pMaxSequence = 0
        Try
            dsTemp = cls00Connection.getDataSet("SELECT MAX(CAST(REPLACE(Sequence,'-','') AS DECIMAL(18,0))) as M " &
                "FROM m02PayableDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' ", vpConnStr)
            If dsTemp.Tables(0).Rows.Count > 0 Then
                pMaxSequence = Val(dsTemp.Tables(0).Rows(0)!M.ToString)
            Else
                pMaxSequence = 0
            End If
            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<f02PayableEditDet.pMaxSequence> " & ex.Message)
        End Try
    End Function

    Public Sub UpdateHeaderBASE_GST(ByVal pVoucherNumber As String) '[CHENGWENKAI]ST201303-66 1127 11032013
        If pVoucherNumber = "" Then Exit Sub
        Dim dsAPHeaderInfo As New DataSet
        Try
            dsAPHeaderInfo = cls00Connection.getDataSet("SELECT * FROM M02PAYABLE WHERE VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "' ", vpConnStr)
            If dsAPHeaderInfo.Tables(0).Rows.Count <= 0 Then Exit Sub
            ' Only recalculate GST if the parameter is SET to Y
            If vppPayableRecalGst <> "Y" Then Exit Sub

            If cls02Period.Period_LOCK(dsAPHeaderInfo.Tables(0).Rows(0)!CalendarPeriod.ToString, "ApLockE") = "Y" Then '[CHENGWENKAI]ST201305-145 1043 29052013
                Exit Sub
            End If

            'Dim strVoucherNumber As String = ""
            Dim dblTaxBaseSR As Double, dblGstBaseSR As Double, dblGstBase As Double, dblGstBaseDiff As Double
            Dim dblValueOriginal As Double, dblValueBaseEx As Double, dblValueBase As Double, dblValueBaseDiff As Double
            Dim dsTemp As New DataSet
            ' 1, Retrieve ValueOriginal
            dblValueOriginal = 0
            dsTemp = cls00Connection.getDataSet("SELECT SUM(ValueOriginal) as ValueOriginalSUM FROM M02PAYABLEDET WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' ", vpConnStr)
            If dsTemp.Tables(0).Rows.Count > 0 Then dblValueOriginal = Val(dsTemp.Tables(0).Rows(0)!ValueOriginalSUM.ToString)
            dsTemp.Clear()
            dsTemp.Dispose()
            ' 2, Cal Value Base
            dblValueBaseEx = cls00Regional.Number_Round(dblValueOriginal * Val(dsAPHeaderInfo.Tables(0).Rows(0)!ExchangeRate.ToString), 2)

            ' 3, Retrieve ValueBase
            dblValueBase = 0
            dsTemp = cls00Connection.getDataSet("SELECT SUM(ValueBase) AS ValueBaseSUM FROM M02PAYABLEDET WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' ", vpConnStr)
            If dsTemp.Tables(0).Rows.Count > 0 Then dblValueBase = Val(dsTemp.Tables(0).Rows(0)!ValueBaseSUM.ToString)
            dsTemp.Clear()
            dsTemp.Dispose()

            ' 4, Cal Value Base Diff
            dblValueBaseDiff = cls00Regional.Number_Round(dblValueBaseEx - dblValueBase, 2)

            If dblValueBaseDiff <> 0 Then
                dsTemp = cls00Connection.getDataSet("SELECT Code FROM M02PAYABLEDET WHERE VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "' AND GST = 'SR' ", vpConnStr)

                If dsTemp.Tables(0).Rows.Count > 0 Then
                    cls00Connection.UpdateData("UPDATE M02PAYABLEDET SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', ValueBase = ValueBase + " & dblValueBaseDiff & " , TaxBase = TaxBase +  " & dblValueBaseDiff & "  WHERE Code =" & dsTemp.Tables(0).Rows(0)!code.ToString & " ", vpConnStr)
                Else
                    dsTemp.Clear()
                    dsTemp = cls00Connection.getDataSet("SELECT Code FROM M02PAYABLEDET WHERE VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "'", vpConnStr)

                    If dsTemp.Tables(0).Rows.Count > 0 Then
                        cls00Connection.UpdateData("UPDATE M02PAYABLEDET SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', ValueBase = ValueBase + " & dblValueBaseDiff & " ,TaxBase = TaxBase +  " & dblValueBaseDiff & " where code =" & dsTemp.Tables(0).Rows(0)!code.ToString & " ", vpConnStr)
                    End If
                End If

                dsTemp.Clear()
                dsTemp.Dispose()
            End If

            ' 1, Retrieve Tax Base
            dblTaxBaseSR = 0
            dsTemp = cls00Connection.getDataSet("SELECT SUM(TaxBase) AS TaxBaseSR FROM M02PAYABLEDET WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' AND GST = 'SR' ", vpConnStr)
            If dsTemp.Tables(0).Rows.Count > 0 Then dblTaxBaseSR = Val(dsTemp.Tables(0).Rows(0)!TaxBaseSR.ToString)
            dsTemp.Clear()
            dsTemp.Dispose()

            '' 2, Cal Gst Base
            Dim LNperiodGstRate As Double
            LNperiodGstRate = cls00GST.m02Period_GstRate(dsAPHeaderInfo.Tables(0).Rows(0)!CalendarPeriod.ToString)

            If LNperiodGstRate <> 0 Then
                ' Calculate GST Base using Period > GST Rate
                dblGstBaseSR = cls00Regional.Number_Round(dblTaxBaseSR * LNperiodGstRate / 100, 2)
            Else
                ' Calculate GST Base using Parameter > GST SR Rate
                dblGstBaseSR = cls00Regional.Number_Round(dblTaxBaseSR * vppGstSrRate / 100, 2)
            End If

            ' 3, Retrieve ValueBase
            dblGstBase = 0
            dsTemp = cls00Connection.getDataSet("SELECT SUM(GstBase) as GstBase FROM M02PAYABLEDET WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' AND GST = 'SR' ", vpConnStr)
            If dsTemp.Tables(0).Rows.Count > 0 Then dblGstBase = Val(dsTemp.Tables(0).Rows(0)!GSTBase.ToString)
            ' 4, Cal Gst Diff
            dblGstBaseDiff = cls00Regional.Number_Round(dblGstBaseSR - dblGstBase, 2)

            dsTemp.Clear()
            dsTemp.Dispose()

            If dblGstBaseDiff <> 0 Or dblValueBaseDiff <> 0 Then
                dsTemp = cls00Connection.getDataSet("SELECT code,Currency FROM M02PAYABLEDET WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' AND GST = 'SR' ", vpConnStr)
                If dsTemp.Tables(0).Rows.Count > 0 Then
                    cls00Connection.UpdateData("UPDATE M02PAYABLEDET SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', GSTBase = GSTBase + " & dblGstBaseDiff & " WHERE Code =" & dsTemp.Tables(0).Rows(0)!code.ToString & " ", vpConnStr)
                    If dsTemp.Tables(0).Rows(0)!Currency.ToString = vppCurrBase Then
                        cls00Connection.UpdateData("UPDATE M02PAYABLEDET SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', GSTOriginal = GSTBase WHERE Code =" & dsTemp.Tables(0).Rows(0)!code.ToString & " ", vpConnStr)
                    End If
                End If
            End If

            dsTemp.Clear()
            dsTemp.Dispose()

            dsAPHeaderInfo.Clear()
            dsAPHeaderInfo.Dispose()
        Catch ex As Exception
            MsgBox("<z02Payable.UpdateHeaderBASE_GST> " & ex.Message)
        End Try

    End Sub

    Public Sub m02AP16_PeriodProcess(ByVal pContactType As String, ByVal pCustCode As String,
    ByVal pCalPeriod As String, ByVal pDateFrom As String, Optional ByVal pMonthType As Integer = 0, Optional ByVal pCalPeriod2 As String = "", Optional ByVal pYear As String = "", Optional ByVal pCNAsReceipt As Boolean = True)

        If pCalPeriod2 <= pCalPeriod Then pCalPeriod2 = pCalPeriod

        Try
            Dim strSqlRear As String, strSql As String
            strSqlRear = "WHERE ContactType LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " _
                 & "AND CustCode = '" & cls00Regional.String_Filter(pCustCode) & "' "

            ' Clear
            cls00Connection.UpdateData("DELETE FROM m02AP16 " & strSqlRear, vpConnStr)

            ' Insert Sales <= the Period 
            cls00Connection.UpdateData("INSERT INTO m02AP16(VoucherDate,Type,VoucherNumber,DebitO,CreditO,BalanceO,DebitBaseO,CreditBaseO,BalanceBaseO," &
                "ContactType,CustCode,CalPeriod,Comments,ReferenceYour,Currency) " &
                "SELECT SalesDate,DocType,VoucherNumber,0,ValueOriginal+GstOriginal,0,0,ValueBase+GstBase,0," &
                "ContactType,CustCode,CalendarPeriod,Comments,ReferenceYour,Currency " &
                "FROM m02Payable WHERE PostStatus='P' AND ContactType LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " &
                "AND CustCode LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " &
                "AND CalendarPeriod <= '" & pCalPeriod2 & "' " &
                "AND DocType <> 'RECV' AND DocType <> 'PAYV' AND DocType <> 'JRNV' ", vpConnStr)

            cls00Connection.UpdateData("INSERT INTO m02AP16(VoucherDate,Type,VoucherNumber,DebitO,CreditO,BalanceO,DebitBaseO,CreditBaseO,BalanceBaseO," &
               "ContactType,CustCode,CalPeriod,Comments,ReferenceYour,Currency) " &
               "SELECT MAX(A.PaymentDate),'PAYV',A.VoucherNumber,SUM(B.AppliedOriginal),0,0,SUM(B.AppliedBase),0,0," &
               "MAX(b.ContactType ),MAX(b.CustCode),MAX(A.CalendarPeriod),'',MAX(A.Cheque),B.Currency " &
               "FROM m02Payv A, m02PayvDet B WHERE A.VoucherNumber = B.VoucherNumber AND A.PostStatus='P' " &
               "AND b.ContactType  LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " &
               "AND b.CustCode LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " &
               "AND A.CalendarPeriod <= '" & pCalPeriod2 & "' " &
               "AND (B.SubCode = 'APIN' OR B.SubCode = 'APLD') " &
               "GROUP BY A.VoucherNumber,B.Currency ", vpConnStr)

            ' Insert Journal Details <= the Period, Group By vouchernumber 
            cls00Connection.UpdateData("INSERT INTO m02AP16(VoucherDate,Type,VoucherNumber,DebitO,CreditO,BalanceO,DebitBaseO,CreditBaseO,BalanceBaseO," &
                "ContactType,CustCode,CalPeriod,Comments,ReferenceYour,Currency) " &
                "SELECT MAX(A.JournalDate),'JRNV',MAX(A.VoucherNumber),SUM(B.DebitOriginal)-SUM(B.CreditOriginal),0,0,SUM(B.DebitBase)-SUM(B.CreditBase),0,0," &
                "MAX(B.ContactType),MAX(B.CustCode),MAX(CalendarPeriod),'','',MAX(B.Currency) " &
                "FROM m02Jrnv A, m02JrnvDet B WHERE A.VoucherNumber=B.VoucherNumber AND A.PostStatus='P' " &
                "AND B.ContactType LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " &
                "AND B.CustCode LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " &
                "AND A.CalendarPeriod <= '" & pCalPeriod2 & "' " &
                "AND (B.Sub = 'APIN' OR B.Sub = 'APLD') " &
                "GROUP BY A.VoucherNumber ", vpConnStr)

            ' Update -CreditO to DebitO, -DebitO to CreditO
            cls00Connection.UpdateData("Update m02AP16 SET CreditO = CreditO-DebitO,DebitO = 0 " & strSqlRear & " AND DebitO < 0 ", vpConnStr)
            cls00Connection.UpdateData("Update m02AP16 SET DebitO = DebitO-CreditO,CreditO = 0 " & strSqlRear & " AND CreditO < 0 ", vpConnStr)

            cls00Connection.UpdateData("Update m02AP16 SET CreditBaseO = CreditBaseO-DebitBaseO,DebitBaseO = 0 " & strSqlRear & " AND DebitBaseO < 0 ", vpConnStr)
            cls00Connection.UpdateData("Update m02AP16 SET DebitBaseO = DebitBaseO-CreditBaseO,CreditBaseO = 0 " & strSqlRear & " AND CreditBaseO < 0 ", vpConnStr)

            cls00Connection.UpdateData("DELETE FROM m02AP16 " & strSqlRear & " AND DEBITBaseO = 0 AND CreditBaseO = 0 ", vpConnStr)

            cls00Connection.UpdateData("DELETE FROM m02AP16 " & strSqlRear & " AND DEBITO = 0 AND CreditO = 0 ", vpConnStr)

            ' Update Type, Comments (Clear Comments if not ARCN)
            cls00Connection.UpdateData("UPDATE m02AP16 SET Comments = '' " & strSqlRear & " AND Type <> 'APCN' ", vpConnStr)

            cls00Connection.UpdateData("UPDATE m02AP16 SET Type = 'PAYABLE' " & strSqlRear & " AND (Type = 'APIN' OR Type = 'APSJ') ", vpConnStr)
            cls00Connection.UpdateData("UPDATE m02AP16 SET Type = 'CREDIT NOTE' " & strSqlRear & " AND Type = 'APCN' ", vpConnStr)
            cls00Connection.UpdateData("UPDATE m02AP16 SET Type = 'DEBIT NOTE' " & strSqlRear & " AND Type = 'APDN' ", vpConnStr)
            cls00Connection.UpdateData("UPDATE m02AP16 SET TYPE = 'PAYMENT' " & strSqlRear & " AND Type = 'PAYV' ", vpConnStr)
            cls00Connection.UpdateData("UPDATE m02AP16 SET TYPE = 'JOURNAL' " & strSqlRear & " AND Type = 'JRNV' ", vpConnStr)

            ' Get the Opening and the Outstanding amount for Open Ledger
            ' Initially, get the Aging & B/F amt then calculate the Balance of the each Doc for the period
            ' selected for printing
            ' Compute the BalanceO Based on Date,Type,Code
            Dim ds02AR29 As DataSet = Nothing, dt02AR29 As DataTable = Nothing, dr02AR29 As DataRow = Nothing
            Dim ds02Temp As DataSet = Nothing, dblBalance As Double,
                strPeriodB4 As String

            Dim ds02AR29Base As DataSet = Nothing, dt02AR29Base As DataTable = Nothing, dr02AR29Base As DataRow = Nothing
            Dim ds02TempBase As DataSet = Nothing, dblBalanceBase As Double,
                strPeriodB4Base As String

            ' Update Account Date Based On Sales Inv's SalesDate
            ' Copy Over
            cls00Connection.UpdateData("Update m02AP16 SET AccountDate = VoucherDate " & strSqlRear, vpConnStr)

            If pMonthType = 12 Then
                Call m02AP16_GetAging_year(pContactType, pCustCode, pCalPeriod2)
                Call m02AP16_BringFoward_year(pContactType, pCustCode, pDateFrom)
            Else
                Call m02AP16_GetAging(pContactType, pCustCode, pCalPeriod2)
                Call m02AP16_BringFoward(pContactType, pCustCode, pDateFrom)
            End If

            ' Get Opening Balance amt
            strPeriodB4 = Left(pCalPeriod, 4) & Format(Val(Right(pCalPeriod, 2)) - 1, "00")
            strSql = "SELECT BalanceO FROM m02AP16 " & strSqlRear & "AND CalPeriod <= '" & strPeriodB4 & "' "

            ds02Temp = cls00Connection.getDataSet(strSql, vpConnStr)
            If ds02Temp.Tables(0).Rows.Count > 0 Then
                dblBalance = Val(ds02Temp.Tables(0).Rows(0)!BalanceO & "")
            End If

            strSql = "SELECT * FROM m02AP16 " & strSqlRear & "AND CalPeriod >= '" & pCalPeriod & "' " _
                  & "AND CalPeriod <= '" & pCalPeriod2 & "' ORDER BY VoucherDate, Type "
            ds02AR29 = cls00Connection.getDataSet(strSql, vpConnStr)

            If ds02AR29.Tables(0).Rows.Count > 0 Then
                dt02AR29 = ds02AR29.Tables(0)
                For Each dr02AR29 In dt02AR29.Rows
                    dblBalance = dblBalance + Val(dr02AR29!CreditO & "") - Val(dr02AR29!DEBITO & "")
                    strSql = "UPDATE m02AP16 SET BalanceO = " & Val(dblBalance) & " " _
                          & "WHERE VoucherNumber = '" & cls00Regional.String_Filter(dr02AR29!VoucherNumber & "") & "' " _
                          & "AND Code = " & dr02AR29!Code & " "
                    cls00Connection.UpdateData(strSql, vpConnStr)
                Next
            End If

            ' Get Opening BalanceBase amt
            strPeriodB4Base = Left(pCalPeriod, 4) & Format(Val(Right(pCalPeriod, 2)) - 1, "00")
            strSql = "SELECT BalanceBaseO FROM m02AP16 " & strSqlRear & "AND CalPeriod <= '" & strPeriodB4Base & "' "

            ds02TempBase = cls00Connection.getDataSet(strSql, vpConnStr)
            If ds02TempBase.Tables(0).Rows.Count > 0 Then
                dblBalanceBase = Val(ds02TempBase.Tables(0).Rows(0)!BalanceBaseO & "")
            End If

            strSql = "SELECT * FROM m02AP16 " & strSqlRear & "AND CalPeriod >= '" & pCalPeriod & "' " _
                  & "AND CalPeriod <= '" & pCalPeriod2 & "' ORDER BY VoucherDate, Type "
            ds02AR29Base = cls00Connection.getDataSet(strSql, vpConnStr)

            If ds02AR29Base.Tables(0).Rows.Count > 0 Then
                dt02AR29Base = ds02AR29Base.Tables(0)
                For Each dr02AR29Base In dt02AR29Base.Rows
                    dblBalanceBase = dblBalanceBase + Val(dr02AR29Base!CreditBaseO & "") - Val(dr02AR29Base!DEBITBASEO & "")
                    strSql = "UPDATE m02AP16 SET BalanceBaseO = " & Val(dblBalanceBase) _
                          & " WHERE VoucherNumber = '" & cls00Regional.String_Filter(dr02AR29Base!VoucherNumber & "") & "' " _
                          & "AND Code = " & dr02AR29Base!Code & " "
                    cls00Connection.UpdateData(strSql, vpConnStr)
                Next
            End If
        Catch ex As Exception
            MsgBox("<z02Sales.m02AP16_PeriodProcess> " & ex.Message)
        End Try
    End Sub

    Public Sub m02AP16_PeriodProcessWithCurrency(ByVal pContactType As String, ByVal pCustCode As String,
    ByVal pCalPeriod As String, ByVal pDateFrom As String, Optional ByVal pMonthType As Integer = 0, Optional ByVal pCalPeriod2 As String = "", Optional ByVal pYear As String = "", Optional ByVal pCNAsReceipt As Boolean = True)

        If pCalPeriod2 <= pCalPeriod Then pCalPeriod2 = pCalPeriod

        Try
            Dim strSqlRear As String, strSql As String
            strSqlRear = "WHERE ContactType LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " _
                 & "AND CustCode = '" & cls00Regional.String_Filter(pCustCode) & "' "

            ' Clear
            cls00Connection.UpdateData("DELETE FROM m02AP16 " & strSqlRear, vpConnStr)

            ' Insert Sales <= the Period 
            cls00Connection.UpdateData("INSERT INTO m02AP16(VoucherDate,Type,VoucherNumber,DebitO,CreditO,BalanceO,DebitBaseO,CreditBaseO,BalanceBaseO," &
                "ContactType,CustCode,CalPeriod,Comments,ReferenceYour,Currency) " &
                "SELECT SalesDate,DocType,VoucherNumber,0,ValueOriginal+GstOriginal,0,0,ValueBase+GstBase,0," &
                "ContactType,CustCode,CalendarPeriod,Comments,ReferenceYour,Currency " &
                "FROM m02Payable WHERE PostStatus='P' AND ContactType LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " &
                "AND CustCode LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " &
                "AND CalendarPeriod <= '" & pCalPeriod2 & "' " &
                "AND DocType <> 'RECV' AND DocType <> 'PAYV' AND DocType <> 'JRNV' ", vpConnStr)

            cls00Connection.UpdateData("INSERT INTO m02AP16(VoucherDate,Type,VoucherNumber,DebitO,CreditO,BalanceO,DebitBaseO,CreditBaseO,BalanceBaseO," &
               "ContactType,CustCode,CalPeriod,Comments,ReferenceYour,Currency) " &
               "SELECT MAX(A.PaymentDate),'PAYV',A.VoucherNumber,SUM(B.AppliedOriginal),0,0,SUM(B.AppliedBase),0,0," &
               "MAX(b.ContactType ),MAX(b.CustCode),MAX(A.CalendarPeriod),'',MAX(A.Cheque),B.Currency " &
               "FROM m02Payv A, m02PayvDet B WHERE A.VoucherNumber = B.VoucherNumber AND A.PostStatus='P' " &
               "AND b.ContactType  LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " &
               "AND b.CustCode LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " &
               "AND A.CalendarPeriod <= '" & pCalPeriod2 & "' " &
               "AND (B.SubCode = 'APIN' OR B.SubCode = 'APLD') " &
               "GROUP BY A.VoucherNumber,B.Currency ", vpConnStr)


            ' Insert Journal Details <= the Period, Group By vouchernumber 
            cls00Connection.UpdateData("INSERT INTO m02AP16(VoucherDate,Type,VoucherNumber,DebitO,CreditO,BalanceO,DebitBaseO,CreditBaseO,BalanceBaseO," &
                "ContactType,CustCode,CalPeriod,Comments,ReferenceYour,Currency) " &
                "SELECT MAX(A.JournalDate),'JRNV',MAX(A.VoucherNumber),SUM(B.DebitOriginal)-SUM(B.CreditOriginal),0,0,SUM(B.DebitBase)-SUM(B.CreditBase),0,0," &
                "MAX(B.ContactType),MAX(B.CustCode),MAX(CalendarPeriod),'','',B.Currency " &
                "FROM m02Jrnv A, m02JrnvDet B WHERE A.VoucherNumber=B.VoucherNumber AND A.PostStatus='P' " &
                "AND B.ContactType LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " &
                "AND B.CustCode LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " &
                "AND A.CalendarPeriod <= '" & pCalPeriod2 & "' " &
                "AND (B.Sub = 'APIN' OR B.Sub = 'APLD') " &
                "GROUP BY A.VoucherNumber,B.Currency ", vpConnStr)

            ' Update -CreditO to DebitO, -DebitO to CreditO
            cls00Connection.UpdateData("Update m02AP16 SET CreditO = CreditO-DebitO,DebitO = 0 " & strSqlRear & " AND DebitO < 0 ", vpConnStr)
            cls00Connection.UpdateData("Update m02AP16 SET DebitO = DebitO-CreditO,CreditO = 0 " & strSqlRear & " AND CreditO < 0 ", vpConnStr)

            cls00Connection.UpdateData("Update m02AP16 SET CreditBaseO = CreditBaseO-DebitBaseO,DebitBaseO = 0 " & strSqlRear & " AND DebitBaseO < 0 ", vpConnStr)
            cls00Connection.UpdateData("Update m02AP16 SET DebitBaseO = DebitBaseO-CreditBaseO,CreditBaseO = 0 " & strSqlRear & " AND CreditBaseO < 0 ", vpConnStr)

            cls00Connection.UpdateData("DELETE FROM m02AP16 " & strSqlRear & " AND DEBITBaseO = 0 AND CreditBaseO = 0 ", vpConnStr)

            cls00Connection.UpdateData("DELETE FROM m02AP16 " & strSqlRear & " AND DEBITO = 0 AND CreditO = 0 ", vpConnStr)

            ' Update Type, Comments (Clear Comments if not ARCN)
            cls00Connection.UpdateData("UPDATE m02AP16 SET Comments = '' " & strSqlRear & " AND Type <> 'APCN' ", vpConnStr)

            cls00Connection.UpdateData("UPDATE m02AP16 SET Type = 'PAYABLE' " & strSqlRear & " AND (Type = 'APIN' OR Type = 'APSJ') ", vpConnStr)
            cls00Connection.UpdateData("UPDATE m02AP16 SET Type = 'CREDIT NOTE' " & strSqlRear & " AND Type = 'APCN' ", vpConnStr)
            cls00Connection.UpdateData("UPDATE m02AP16 SET Type = 'DEBIT NOTE' " & strSqlRear & " AND Type = 'APDN' ", vpConnStr)
            cls00Connection.UpdateData("UPDATE m02AP16 SET TYPE = 'PAYMENT' " & strSqlRear & " AND Type = 'PAYV' ", vpConnStr)
            cls00Connection.UpdateData("UPDATE m02AP16 SET TYPE = 'JOURNAL' " & strSqlRear & " AND Type = 'JRNV' ", vpConnStr)

            ' Get the Opening and the Outstanding amount for Open Ledger
            ' Initially, get the Aging & B/F amt then calculate the Balance of the each Doc for the period
            ' selected for printing
            ' Compute the BalanceO Based on Date,Type,Code
            Dim ds02AR29 As DataSet = Nothing, dt02AR29 As DataTable = Nothing, dr02AR29 As DataRow = Nothing
            Dim ds02Temp As DataSet = Nothing, dblBalance As Double,
                strPeriodB4 As String

            Dim ds02AR29Base As DataSet = Nothing, dt02AR29Base As DataTable = Nothing, dr02AR29Base As DataRow = Nothing
            Dim ds02TempBase As DataSet = Nothing, dblBalanceBase As Double,
                strPeriodB4Base As String

            ' Update Account Date Based On Sales Inv's SalesDate
            ' Copy Over
            cls00Connection.UpdateData("Update m02AP16 SET AccountDate = VoucherDate " & strSqlRear, vpConnStr)

            Dim dsTmp As DataSet = cls00Connection.getDataSet("select distinct currency from m02AP16 WHERE " &
                                                                "ContactType = '" & cls00Regional.String_Filter(pContactType) & "' AND " &
                                                                "CustCode = '" & cls00Regional.String_Filter(pCustCode) & "' AND " &
                                                                "CalPeriod <= '" & cls00Regional.String_Filter(pCalPeriod2) & "' ")
            If RowCount(dsTmp) > 0 Then
                For i = 0 To RowCount(dsTmp) - 1
                    If pMonthType = 12 Then
                        Call m02AP16_GetAging_year(pContactType, pCustCode, pCalPeriod2, GetDsValue(dsTmp, "currency", i))
                        Call m02AP16_BringFoward_year(pContactType, pCustCode, pDateFrom, GetDsValue(dsTmp, "currency", i))
                    Else
                        Call m02AP16_GetAging(pContactType, pCustCode, pCalPeriod2, GetDsValue(dsTmp, "currency", i))
                        Call m02AP16_BringFoward(pContactType, pCustCode, pDateFrom, GetDsValue(dsTmp, "currency", i))
                    End If
                Next
            Else
                If pMonthType = 12 Then
                    Call m02AP16_GetAging_year(pContactType, pCustCode, pCalPeriod2)
                    Call m02AP16_BringFoward_year(pContactType, pCustCode, pDateFrom)
                Else
                    Call m02AP16_GetAging(pContactType, pCustCode, pCalPeriod2)
                    Call m02AP16_BringFoward(pContactType, pCustCode, pDateFrom)
                End If
            End If

            ' Get Opening Balance amt
            strPeriodB4 = Left(pCalPeriod, 4) & Format(Val(Right(pCalPeriod, 2)) - 1, "00")
            strSql = "SELECT BalanceO FROM m02AP16 " & strSqlRear & "AND CalPeriod <= '" & strPeriodB4 & "' "

            ds02Temp = cls00Connection.getDataSet(strSql, vpConnStr)
            If ds02Temp.Tables(0).Rows.Count > 0 Then
                dblBalance = Val(ds02Temp.Tables(0).Rows(0)!BalanceO & "")
            End If

            strSql = "SELECT * FROM m02AP16 " & strSqlRear & "AND CalPeriod >= '" & pCalPeriod & "' " _
                  & "AND CalPeriod <= '" & pCalPeriod2 & "' ORDER BY VoucherDate, Type "
            ds02AR29 = cls00Connection.getDataSet(strSql, vpConnStr)

            If ds02AR29.Tables(0).Rows.Count > 0 Then
                dt02AR29 = ds02AR29.Tables(0)
                For Each dr02AR29 In dt02AR29.Rows
                    dblBalance = dblBalance + Val(dr02AR29!CreditO & "") - Val(dr02AR29!DEBITO & "")
                    strSql = "UPDATE m02AP16 SET BalanceO = " & Val(dblBalance) & " " _
                          & "WHERE VoucherNumber = '" & cls00Regional.String_Filter(dr02AR29!VoucherNumber & "") & "' " _
                          & "AND Code = " & dr02AR29!Code & " "
                    cls00Connection.UpdateData(strSql, vpConnStr)
                Next
            End If

            ' Get Opening BalanceBase amt
            strPeriodB4Base = Left(pCalPeriod, 4) & Format(Val(Right(pCalPeriod, 2)) - 1, "00")
            strSql = "SELECT BalanceBaseO FROM m02AP16 " & strSqlRear & "AND CalPeriod <= '" & strPeriodB4Base & "' "

            ds02TempBase = cls00Connection.getDataSet(strSql, vpConnStr)
            If ds02TempBase.Tables(0).Rows.Count > 0 Then
                dblBalanceBase = Val(ds02TempBase.Tables(0).Rows(0)!BalanceBaseO & "")
            End If

            strSql = "SELECT * FROM m02AP16 " & strSqlRear & "AND CalPeriod >= '" & pCalPeriod & "' " _
                  & "AND CalPeriod <= '" & pCalPeriod2 & "' ORDER BY VoucherDate, Type "
            ds02AR29Base = cls00Connection.getDataSet(strSql, vpConnStr)

            If ds02AR29Base.Tables(0).Rows.Count > 0 Then
                dt02AR29Base = ds02AR29Base.Tables(0)
                For Each dr02AR29Base In dt02AR29Base.Rows
                    dblBalanceBase = dblBalanceBase + Val(dr02AR29Base!CreditBaseO & "") - Val(dr02AR29Base!DEBITBaseO & "")
                    strSql = "UPDATE m02AP16 SET BalanceBaseO = " & Val(dblBalanceBase) _
                          & " WHERE VoucherNumber = '" & cls00Regional.String_Filter(dr02AR29Base!VoucherNumber & "") & "' " _
                          & "AND Code = " & dr02AR29Base!Code & " "
                    cls00Connection.UpdateData(strSql, vpConnStr)
                Next
            End If
        Catch ex As Exception
            MsgBox("<z02Sales.m02AP16_PeriodProcess> " & ex.Message)
        End Try
    End Sub

    Private Sub m02AP16_GetAging_year(ByVal pContactType As String, ByVal pCustCode As String, ByVal pCalPeriod As String, Optional pCurrency As String = "")
        ' 1-30; 31-60; 61-90; 91-120; 120-150; 150-180; 180-210; 210-240; 240-270; 270-300; 300-330; 330-360;
        Dim dblCredit As Double
        Dim dblDebit30 As Double, dblDebit60 As Double, dblDebit90 As Double, dblDebit120 As Double, dblDebit150 As Double
        Dim dblDebit180 As Double, dblDebit210 As Double, dblDebit240 As Double, dblDebit270 As Double, dblDebit300 As Double
        Dim dblDebit330 As Double, dblDebit360 As Double

        Dim dblCreditBase As Double
        Dim dblDebitBase30 As Double, dblDebitBase60 As Double, dblDebitBase90 As Double, dblDebitBase120 As Double, dblDebitBase150 As Double
        Dim dblDebitBase180 As Double, dblDebitBase210 As Double, dblDebitBase240 As Double, dblDebitBase270 As Double, dblDebitBase300 As Double
        Dim dblDebitBase330 As Double, dblDebitBase360 As Double

        Dim dsTemp As DataSet = Nothing, strSql As String
        strSql = " WHERE " &
                "ContactType = '" & cls00Regional.String_Filter(pContactType) & "' AND " &
                "CustCode = '" & cls00Regional.String_Filter(pCustCode) & "' AND " &
                "CalPeriod <= '" & cls00Regional.String_Filter(pCalPeriod) & "' "

        If pCurrency <> "" Then
            strSql = strSql & " AND Currency='" & pCurrency & "'"
        End If

        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) as A ,SUM(DEBITBASEO) as B FROM m02AP16 " & strSql, vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblCredit = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblCreditBase = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblCredit = 0
            dblCreditBase = 0
        End If

        Dim strCalPeriod30 As String, strCalPeriod60 As String, strCalPeriod90 As String, strCalPeriod120 As String,
            strCalPeriod150 As String, strCalPeriod180 As String, strCalPeriod210 As String, strCalPeriod240 As String,
            strCalPeriod270 As String, strCalPeriod300 As String, strCalPeriod330 As String, strCalPeriod360 As String

        strCalPeriod30 = pCalcAgingYear(pCalPeriod, 0)
        strCalPeriod60 = pCalcAgingYear(pCalPeriod, 1)
        strCalPeriod90 = pCalcAgingYear(pCalPeriod, 2)
        strCalPeriod120 = pCalcAgingYear(pCalPeriod, 3)
        strCalPeriod150 = pCalcAgingYear(pCalPeriod, 4)
        strCalPeriod180 = pCalcAgingYear(pCalPeriod, 5)
        strCalPeriod210 = pCalcAgingYear(pCalPeriod, 6)
        strCalPeriod240 = pCalcAgingYear(pCalPeriod, 7)
        strCalPeriod270 = pCalcAgingYear(pCalPeriod, 8)
        strCalPeriod300 = pCalcAgingYear(pCalPeriod, 9)
        strCalPeriod330 = pCalcAgingYear(pCalPeriod, 10)
        strCalPeriod360 = pCalcAgingYear(pCalPeriod, 11)

        ' Debit30 
        dsTemp = cls00Connection.getDataSet("SELECT SUM(CREDITO) AS A,SUM(CREDITBASEO) AS B FROM m02AP16 " _
            & strSql & " AND CALPERIOD='" & strCalPeriod30 & "' ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit30 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase30 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit30 = 0
            dblDebitBase30 = 0
        End If

        ' Debit60 
        dsTemp = cls00Connection.getDataSet("SELECT SUM(CREDITO) AS A,SUM(CREDITBASEO) AS B FROM m02AP16 " _
            & strSql & " AND CALPERIOD='" & strCalPeriod60 & "' ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit60 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase60 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit60 = 0
            dblDebitBase60 = 0
        End If

        ' Debit90 
        dsTemp = cls00Connection.getDataSet("SELECT SUM(CREDITO) AS A,SUM(CREDITBASEO) AS B FROM m02AP16 " _
            & strSql & " AND CALPERIOD='" & strCalPeriod90 & "' ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit90 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase90 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit90 = 0
            dblDebitBase90 = 0
        End If

        ' Debit120 
        dsTemp = cls00Connection.getDataSet("SELECT SUM(CREDITO) AS A,SUM(CREDITBASEO) AS B FROM m02AP16 " _
            & strSql & " AND CALPERIOD='" & strCalPeriod120 & "' ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit120 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase120 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit120 = 0
            dblDebitBase120 = 0
        End If

        ' Debit150 
        dsTemp = cls00Connection.getDataSet("SELECT SUM(CREDITO) AS A,SUM(CREDITBASEO) AS B FROM m02AP16 " _
            & strSql & " AND CALPERIOD='" & strCalPeriod150 & "' ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit150 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase150 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit150 = 0
            dblDebitBase150 = 0
        End If

        ' Debit180 
        dsTemp = cls00Connection.getDataSet("SELECT SUM(CREDITO) AS A,SUM(CREDITBASEO) AS B FROM m02AP16 " _
            & strSql & " AND CALPERIOD='" & strCalPeriod180 & "' ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit180 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase180 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit180 = 0
            dblDebitBase180 = 0
        End If

        ' Debit210  
        dsTemp = cls00Connection.getDataSet("SELECT SUM(CREDITO) AS A,SUM(CREDITBASEO) AS B FROM m02AP16 " _
            & strSql & " AND CALPERIOD='" & strCalPeriod210 & "' ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit210 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase210 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit210 = 0
            dblDebitBase210 = 0
        End If

        ' Debit240  
        dsTemp = cls00Connection.getDataSet("SELECT SUM(CREDITO) AS A,SUM(CREDITBASEO) AS B FROM m02AP16 " _
            & strSql & " AND CALPERIOD='" & strCalPeriod240 & "' ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit240 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase240 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit240 = 0
            dblDebitBase240 = 0
        End If

        ' Debit270  
        dsTemp = cls00Connection.getDataSet("SELECT SUM(CREDITO) AS A,SUM(CREDITBASEO) AS B FROM m02AP16 " _
            & strSql & " AND CALPERIOD='" & strCalPeriod270 & "' ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit270 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase270 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit270 = 0
            dblDebitBase270 = 0
        End If

        ' Debit300  
        dsTemp = cls00Connection.getDataSet("SELECT SUM(CREDITO) AS A,SUM(CREDITBASEO) AS B FROM m02AP16 " _
            & strSql & " AND CALPERIOD='" & strCalPeriod300 & "' ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit300 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase300 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit300 = 0
            dblDebitBase300 = 0
        End If

        ' Debit330 
        dsTemp = cls00Connection.getDataSet("SELECT SUM(CREDITO) AS A,SUM(CREDITBASEO) AS B FROM m02AP16 " _
            & strSql & " AND CALPERIOD='" & strCalPeriod330 & "' ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit330 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase330 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit330 = 0
            dblDebitBase330 = 0
        End If

        ' Debit360 
        dsTemp = cls00Connection.getDataSet("SELECT SUM(CREDITO) AS A,SUM(CREDITBASEO) AS B FROM m02AP16 " _
            & strSql & " AND CALPERIOD='" & strCalPeriod360 & "' ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit360 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase360 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit360 = 0
            dblDebitBase360 = 0
        End If

        ' Open Ledger method, Deduct from the earlier ones
        If dblCredit <= dblDebit360 Then
            dblDebit360 = dblDebit360 - dblCredit
            dblCredit = 0
        Else
            dblCredit = dblCredit - dblDebit360
            dblDebit360 = 0
        End If

        If dblCreditBase <= dblDebitBase360 Then
            dblDebitBase360 = dblDebitBase360 - dblCreditBase
            dblCreditBase = 0
        Else
            dblCreditBase = dblCreditBase - dblDebitBase360
            dblDebitBase360 = 0
        End If

        If dblCredit <= dblDebit330 Then
            dblDebit330 = dblDebit330 - dblCredit
            dblCredit = 0
        Else
            dblCredit = dblCredit - dblDebit330
            dblDebit330 = 0
        End If

        If dblCreditBase <= dblDebitBase330 Then
            dblDebitBase330 = dblDebitBase330 - dblCreditBase
            dblCreditBase = 0
        Else
            dblCreditBase = dblCreditBase - dblDebitBase330
            dblDebitBase330 = 0
        End If

        If dblCredit <= dblDebit300 Then
            dblDebit300 = dblDebit300 - dblCredit
            dblCredit = 0
        Else
            dblCredit = dblCredit - dblDebit300
            dblDebit300 = 0
        End If

        If dblCreditBase <= dblDebitBase300 Then
            dblDebitBase300 = dblDebitBase300 - dblCreditBase
            dblCreditBase = 0
        Else
            dblCreditBase = dblCreditBase - dblDebitBase300
            dblDebitBase300 = 0
        End If

        If dblCredit <= dblDebit270 Then
            dblDebit270 = dblDebit270 - dblCredit
            dblCredit = 0
        Else
            dblCredit = dblCredit - dblDebit270
            dblDebit270 = 0
        End If

        If dblCreditBase <= dblDebitBase270 Then
            dblDebitBase270 = dblDebitBase270 - dblCreditBase
            dblCreditBase = 0
        Else
            dblCreditBase = dblCreditBase - dblDebitBase270
            dblDebitBase270 = 0
        End If

        If dblCredit <= dblDebit240 Then
            dblDebit240 = dblDebit240 - dblCredit
            dblCredit = 0
        Else
            dblCredit = dblCredit - dblDebit240
            dblDebit240 = 0
        End If

        If dblCreditBase <= dblDebitBase240 Then
            dblDebitBase240 = dblDebitBase240 - dblCreditBase
            dblCreditBase = 0
        Else
            dblCreditBase = dblCreditBase - dblDebitBase240
            dblDebitBase240 = 0
        End If

        If dblCredit <= dblDebit210 Then
            dblDebit210 = dblDebit210 - dblCredit
            dblCredit = 0
        Else
            dblCredit = dblCredit - dblDebit210
            dblDebit210 = 0
        End If

        If dblCreditBase <= dblDebitBase210 Then
            dblDebitBase210 = dblDebitBase210 - dblCreditBase
            dblCreditBase = 0
        Else
            dblCreditBase = dblCreditBase - dblDebitBase210
            dblDebitBase210 = 0
        End If

        If dblCredit <= dblDebit180 Then
            dblDebit180 = dblDebit180 - dblCredit
            dblCredit = 0
        Else
            dblCredit = dblCredit - dblDebit180
            dblDebit180 = 0
        End If

        If dblCreditBase <= dblDebitBase180 Then
            dblDebitBase180 = dblDebitBase180 - dblCreditBase
            dblCreditBase = 0
        Else
            dblCreditBase = dblCreditBase - dblDebitBase180
            dblDebitBase180 = 0
        End If

        If dblCredit <= dblDebit150 Then
            dblDebit150 = dblDebit150 - dblCredit
            dblCredit = 0
        Else
            dblCredit = dblCredit - dblDebit150
            dblDebit150 = 0
        End If

        If dblCreditBase <= dblDebitBase150 Then
            dblDebitBase150 = dblDebitBase150 - dblCreditBase
            dblCreditBase = 0
        Else
            dblCreditBase = dblCreditBase - dblDebitBase150
            dblDebitBase150 = 0
        End If

        If dblCredit <= dblDebit120 Then
            dblDebit120 = dblDebit120 - dblCredit
            dblCredit = 0
        Else
            dblCredit = dblCredit - dblDebit120
            dblDebit120 = 0
        End If

        If dblCreditBase <= dblDebitBase120 Then
            dblDebitBase120 = dblDebitBase120 - dblCreditBase
            dblCreditBase = 0
        Else
            dblCreditBase = dblCreditBase - dblDebitBase120
            dblDebitBase120 = 0
        End If

        If dblCredit <= dblDebit90 Then
            dblDebit90 = dblDebit90 - dblCredit
            dblCredit = 0
        Else
            dblCredit = dblCredit - dblDebit90
            dblDebit90 = 0
        End If

        If dblCreditBase <= dblDebitBase90 Then
            dblDebitBase90 = dblDebitBase90 - dblCreditBase
            dblCreditBase = 0
        Else
            dblCreditBase = dblCreditBase - dblDebitBase90
            dblDebitBase90 = 0
        End If

        If dblCredit <= dblDebit60 Then
            dblDebit60 = dblDebit60 - dblCredit
            dblCredit = 0
        Else
            dblCredit = dblCredit - dblDebit60
            dblDebit60 = 0
        End If

        If dblCreditBase <= dblDebitBase60 Then
            dblDebitBase60 = dblDebitBase60 - dblCreditBase
            dblCreditBase = 0
        Else
            dblCreditBase = dblCreditBase - dblDebitBase60
            dblDebitBase60 = 0
        End If

        ' Last Record
        dblDebit30 = dblDebit30 - dblCredit
        dblCredit = 0

        dblDebitBase30 = dblDebitBase30 - dblCreditBase
        dblCreditBase = 0

        cls00Connection.UpdateData("UPDATE m02AP16 SET  Debit30  = " & dblDebit30 &
                                   ",Debit60  = " & dblDebit60 &
                                   ",Debit90  = " & dblDebit90 &
                                   ",Debit120 = " & dblDebit120 &
                                   ",Debit150 = " & dblDebit150 &
                                   ",Debit180 = " & dblDebit180 &
                                   ",Debit210 = " & dblDebit210 &
                                   ",Debit240 = " & dblDebit240 &
                                   ",Debit270 = " & dblDebit270 &
                                   ",Debit300 = " & dblDebit300 &
                                   ",Debit330 = " & dblDebit330 &
                                   ",Debit360 = " & dblDebit360 &
                                   ",DebitBase30  = " & dblDebitBase30 &
                                   ",DebitBase60  = " & dblDebitBase60 &
                                   ",DebitBase90  = " & dblDebitBase90 &
                                   ",DebitBase120 = " & dblDebitBase120 &
                                   ",DebitBase150 = " & dblDebitBase150 &
                                   ",DebitBase180 = " & dblDebitBase180 &
                                   ",DebitBase210 = " & dblDebitBase210 &
                                   ",DebitBase240 = " & dblDebitBase240 &
                                   ",DebitBase270 = " & dblDebitBase270 &
                                   ",DebitBase300 = " & dblDebitBase300 &
                                   ",DebitBase330 = " & dblDebitBase330 &
                                   ",DebitBase360 = " & dblDebitBase360 & strSql, vpConnStr)
    End Sub

    Private Sub m02AP16_BringFoward_year(ByVal pContactType As String, ByVal pCustCode As String, ByVal pCalPeriod As String, Optional pCurrency As String = "")
        Dim dsTemp As DataSet = Nothing
        Dim strSql As String, strPeriodB4 As String
        Dim dblDebitO As Double, dblCreditO As Double, dblDebitBaseO As Double, dblCreditBaseO As Double

        strPeriodB4 = Left(pCalPeriod, 4) & Format(Val(Right(pCalPeriod, 2)) - 1, "00")
        strSql = " WHERE " &
                "ContactType = '" & cls00Regional.String_Filter(pContactType) & "' AND " &
                "CustCode = '" & cls00Regional.String_Filter(pCustCode) & "' AND " &
                "CalPeriod <= '" & cls00Regional.String_Filter(strPeriodB4) & "' "

        If pCurrency <> "" Then
            strSql = strSql & " AND Currency='" & pCurrency & "'"
        End If

        ' Get the B/F value
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO-CREDITO) AS A,SUM(DEBITBaseO-CREDITBaseO) AS B " _
                                           & "FROM m02AP16 " & strSql, vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebitO = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBaseO = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebitO = 0
            dblDebitBaseO = 0
        End If

        If dblDebitO < 0 Then
            dblCreditO = Math.Abs(dblDebitO)
            dblDebitO = 0
        Else
            dblCreditO = 0
        End If

        If dblDebitBaseO < 0 Then
            dblCreditBaseO = Math.Abs(dblDebitBaseO)
            dblDebitBaseO = 0
        Else
            dblCreditBaseO = 0
        End If

        If (dblDebitO <> 0 Or dblCreditO <> 0) Or (dblDebitBaseO <> 0 Or dblCreditBaseO <> 0) Then
            cls00Connection.UpdateData("INSERT INTO m02AP16(VoucherDate,Type,VoucherNumber,DebitO,CreditO,BalanceO,DebitBaseO,CreditBaseO,BalanceBaseO," &
                "ContactType,CustCode,CalPeriod,Comments,ReferenceYour,Currency," &
                "Debit30,Debit60,Debit90,Debit120,Debit121,Debit150,Debit180,Debit210,Debit240,Debit270,Debit300,Debit330,Debit360," &
                "DebitBase30,DebitBase60,DebitBase90,DebitBase120,DebitBase121,DebitBase150,DebitBase180,DebitBase210,DebitBase240,DebitBase270,DebitBase300,DebitBase330,DebitBase360) " &
                "SELECT TOP 1 NULL,'','B / F'," & dblDebitO & "," & dblCreditO & "," & (dblCreditO - dblDebitO) & "," & dblDebitBaseO & "," & dblCreditBaseO & "," & (dblCreditBaseO - dblDebitBaseO) & "," &
                "'" & cls00Regional.String_Filter(pContactType) & "','" & cls00Regional.String_Filter(pCustCode) & "','','','',Currency," &
                "Debit30,Debit60,Debit90,Debit120,Debit121,Debit150,Debit180,Debit210,Debit240,Debit270,Debit300,Debit330,Debit360," &
                "DebitBase30,DebitBase60,DebitBase90,DebitBase120,DebitBase121,DebitBase150,DebitBase180,DebitBase210,DebitBase240,DebitBase270,DebitBase300,DebitBase330,DebitBase360 " &
                "FROM m02AP16 " & strSql, vpConnStr)
        End If

        ' Delete the past records
        cls00Connection.UpdateData("DELETE FROM m02AP16 " & strSql & " AND VoucherDate IS NOT NULL ", vpConnStr)
    End Sub

    Private Sub m02AP16_GetAging(ByVal pContactType As String, ByVal pCustCode As String, ByVal pCalPeriod As String, Optional pCurrency As String = "")
        '1-30; 31-60; 61-90; 91-120; 121 +
        Dim dblCredit As Double
        Dim dblDebit30 As Double, dblDebit60 As Double, dblDebit90 As Double, dblDebit120 As Double, dblDebit121 As Double

        Dim dblCreditBase As Double
        Dim dblDebitBase30 As Double, dblDebitBase60 As Double, dblDebitBase90 As Double, dblDebitBase120 As Double, dblDebitBase121 As Double

        Dim dsTemp As DataSet = Nothing, vSql As String
        vSql = " WHERE " &
                "ContactType = '" & cls00Regional.String_Filter(pContactType) & "' AND " &
                "CustCode = '" & cls00Regional.String_Filter(pCustCode) & "' AND " &
                "CalPeriod <= '" & cls00Regional.String_Filter(pCalPeriod) & "' "

        If pCurrency <> "" Then
            vSql = vSql & " AND Currency='" & pCurrency & "'"
        End If

        ' Credit  
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) as A,SUM(DEBITBASEO) as B FROM m02AP16 " & vSql, vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblCredit = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblCreditBase = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblCredit = 0
            dblCreditBase = 0
        End If

        Dim LSendDate As String, LSdateDiff As String
        LSendDate = Format(DateAdd("d", -1,
                            DateSerial(Val(Left(pCalPeriod, 4)), Val(Right(pCalPeriod, 2)) + 1, 1)
                            ), "dd/MM/yyyy")
        LSdateDiff = " DateDiff(""d"",VoucherDate, Convert(DateTime,'" & LSendDate & "',103)) "

        ' Debit30 
        dsTemp = cls00Connection.getDataSet("SELECT SUM(CREDITO) AS A,SUM(CREDITBASEO) AS B FROM m02AP16 " _
            & vSql & " AND " & LSdateDiff & " <= 30 ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit30 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase30 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit30 = 0
            dblDebitBase30 = 0
        End If

        ' Debit60 
        dsTemp = cls00Connection.getDataSet("SELECT SUM(CREDITO) AS A,SUM(CREDITBASEO) AS B FROM m02AP16 " _
            & vSql & " AND " & LSdateDiff & " >  30 " & " AND " & LSdateDiff & " <= 60 ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit60 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase60 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit60 = 0
            dblDebitBase60 = 0
        End If

        ' Debit90  
        dsTemp = cls00Connection.getDataSet("SELECT SUM(CREDITO) AS A,SUM(CREDITBASEO) AS B FROM m02AP16 " _
            & vSql & " AND " & LSdateDiff & " >  60 " & " AND " & LSdateDiff & " <= 90 ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit90 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase90 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit90 = 0
            dblDebitBase90 = 0
        End If

        ' Debit120  
        dsTemp = cls00Connection.getDataSet("SELECT SUM(CREDITO) AS A,SUM(CREDITBASEO) AS B FROM m02AP16 " _
            & vSql & " AND " & LSdateDiff & " >  90 " & " AND " & LSdateDiff & " <= 120 ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit120 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase120 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit120 = 0
            dblDebitBase120 = 0
        End If

        ' Debit121
        dsTemp = cls00Connection.getDataSet("SELECT SUM(CREDITO) AS A,SUM(CREDITBASEO) AS B FROM m02AP16 " _
            & vSql & " AND " & LSdateDiff & " > 120 ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit121 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase121 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit121 = 0
            dblDebitBase121 = 0
        End If

        ' Open Ledger method, Deduct from the earlier ones
        If dblCredit <= dblDebit121 Then
            dblDebit121 = dblDebit121 - dblCredit
            dblCredit = 0
        Else
            dblCredit = dblCredit - dblDebit121
            dblDebit121 = 0
        End If

        If dblCreditBase <= dblDebitBase121 Then
            dblDebitBase121 = dblDebitBase121 - dblCreditBase
            dblCreditBase = 0
        Else
            dblCreditBase = dblCreditBase - dblDebitBase121
            dblDebitBase121 = 0
        End If

        If dblCredit <= dblDebit120 Then
            dblDebit120 = dblDebit120 - dblCredit
            dblCredit = 0
        Else
            dblCredit = dblCredit - dblDebit120
            dblDebit120 = 0
        End If

        If dblCreditBase <= dblDebitBase120 Then
            dblDebitBase120 = dblDebitBase120 - dblCreditBase
            dblCreditBase = 0
        Else
            dblCreditBase = dblCreditBase - dblDebitBase120
            dblDebitBase120 = 0
        End If

        If dblCredit <= dblDebit90 Then
            dblDebit90 = dblDebit90 - dblCredit
            dblCredit = 0
        Else
            dblCredit = dblCredit - dblDebit90
            dblDebit90 = 0
        End If

        If dblCreditBase <= dblDebitBase90 Then
            dblDebitBase90 = dblDebitBase90 - dblCreditBase
            dblCreditBase = 0
        Else
            dblCreditBase = dblCreditBase - dblDebitBase90
            dblDebitBase90 = 0
        End If

        If dblCredit <= dblDebit60 Then
            dblDebit60 = dblDebit60 - dblCredit
            dblCredit = 0
        Else
            dblCredit = dblCredit - dblDebit60
            dblDebit60 = 0
        End If

        If dblCreditBase <= dblDebitBase60 Then
            dblDebitBase60 = dblDebitBase60 - dblCreditBase
            dblCreditBase = 0
        Else
            dblCreditBase = dblCreditBase - dblDebitBase60
            dblDebitBase60 = 0
        End If

        ' Last Record
        dblDebit30 = dblDebit30 - dblCredit
        dblCredit = 0

        dblDebitBase30 = dblDebitBase30 - dblCreditBase
        dblCreditBase = 0

        cls00Connection.UpdateData("UPDATE m02AP16 SET  Debit30 = " & dblDebit30 &
                                            ",Debit60 = " & dblDebit60 &
                                            ",Debit90 = " & dblDebit90 &
                                            ",Debit120= " & dblDebit120 &
                                            ",Debit121= " & dblDebit121 &
                                            ",DebitBase30 = " & dblDebitBase30 &
                                            ",DebitBase60 = " & dblDebitBase60 &
                                            ",DebitBase90 = " & dblDebitBase90 &
                                            ",DebitBase120= " & dblDebitBase120 &
                                            ",DebitBase121= " & dblDebitBase121 & vSql, vpConnStr)
    End Sub

    Private Sub m02AP16_BringFoward(ByVal pContactType As String, ByVal pCustCode As String, ByVal pCalPeriod As String, Optional pCurrency As String = "")
        Dim dsTemp As DataSet = Nothing, vSql As String, LNdebitO As Double, LNcreditO As Double, LNdebitBaseO As Double, LNcreditBaseO As Double, LSperiodB4 As String

        Try
            LSperiodB4 = Left(pCalPeriod, 4) & Format(Val(Right(pCalPeriod, 2)) - 1, "00")
            vSql = " WHERE " &
                    "ContactType = '" & cls00Regional.String_Filter(pContactType) & "' AND " &
                    "CustCode = '" & cls00Regional.String_Filter(pCustCode) & "' AND " &
                    "CalPeriod <= '" & cls00Regional.String_Filter(LSperiodB4) & "' "

            If pCurrency <> "" Then
                vSql = vSql & " AND Currency='" & pCurrency & "'"
            End If

            ' Get the B/F value
            dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO-CREDITO) AS A,SUM(DEBITBaseO-CREDITBaseO) AS B FROM m02AP16 " & vSql, vpConnStr)
            If dsTemp.Tables(0).Rows.Count > 0 Then
                LNdebitO = Val(dsTemp.Tables(0).Rows(0)!A & "")
                LNdebitBaseO = Val(dsTemp.Tables(0).Rows(0)!B & "")
            Else
                LNdebitO = 0
                LNdebitBaseO = 0
            End If

            If LNdebitO < 0 Then
                LNcreditO = Math.Abs(LNdebitO)
                LNdebitO = 0
            Else
                LNcreditO = 0
            End If

            If LNdebitBaseO < 0 Then
                LNcreditBaseO = Math.Abs(LNdebitBaseO)
                LNdebitBaseO = 0
            Else
                LNcreditBaseO = 0
            End If

            If (LNdebitO <> 0 Or LNcreditO <> 0) Or (LNdebitBaseO <> 0 Or LNcreditBaseO <> 0) Then
                cls00Connection.UpdateData("INSERT INTO m02AP16(VoucherDate,Type,VoucherNumber,DebitO,CreditO,BalanceO,DebitBaseO,CreditBaseO,BalanceBaseO," &
                    "ContactType,CustCode,CalPeriod,Comments,ReferenceYour,Currency," &
                    "Debit30,Debit60,Debit90,Debit120,Debit121, " &
                    "DebitBase30,DebitBase60,DebitBase90,DebitBase120,DebitBase121) " &
                    "SELECT TOP 1 NULL,'','B / F'," & LNdebitO & "," & LNcreditO & "," & (LNcreditO - LNdebitO) & "," &
                    LNdebitBaseO & "," & LNcreditBaseO & "," & (LNcreditBaseO - LNdebitBaseO) & "," &
                    "'" & cls00Regional.String_Filter(pContactType) & "','" & cls00Regional.String_Filter(pCustCode) & "'," &
                    "'','','',Currency," &
                    "Debit30,Debit60,Debit90,Debit120,Debit121, " &
                    "DebitBase30,DebitBase60,DebitBase90,DebitBase120,DebitBase121 " &
                    "FROM m02AP16 " & vSql, vpConnStr)
            End If

            ' Delete the past records
            cls00Connection.getDataSet("DELETE FROM m02AP16 " & vSql & " AND VoucherDate IS NOT NULL ", vpConnStr)
        Catch ex As Exception
            MsgBox("<z02Sales.m02AP16_BringFoward> " & ex.Message)
        End Try
    End Sub

    Public Sub m02AP17_PeriodProcess(ByVal pContactType As String, ByVal pCustCode As String, ByVal pCalPeriod As String)
        Try
            Dim strSqlRear As String, strSql As String
            strSqlRear = "WHERE ContactType LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " _
                 & "AND CustCode = '" & cls00Regional.String_Filter(pCustCode) & "' AND EntryStaff = '" & cls00Regional.String_Filter(vpStaffId) & "' "

            cls00Connection.UpdateData("DELETE FROM m02AP16 WHERE ContactType LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " _
                 & "AND CustCode = '" & cls00Regional.String_Filter(pCustCode) & "' ", vpConnStr)

            If Not IsDate(pCalPeriod) Then
                m02AP17_InsertData(pContactType, pCustCode, pCalPeriod)
            Else
                'm02Ap17_InsertData_AsPerToday(pContactType, pCustCode, pCalPeriod)
            End If

            ' Update Type, Comments (Clear Comments if not ARCN)
            cls00Connection.UpdateData("UPDATE m02AP16 SET Comments = '' " & strSqlRear & " AND Type NOT IN ('ARDN') ", vpConnStr)

            cls00Connection.UpdateData("UPDATE m02AP16 SET Type = 'PAYABLE' " & strSqlRear & " AND (Type = 'APIN' OR Type = 'APSJ') ", vpConnStr)
            cls00Connection.UpdateData("UPDATE m02AP16 SET Type = 'CREDIT NOTE' " & strSqlRear & " AND Type = 'APCN' ", vpConnStr)
            cls00Connection.UpdateData("UPDATE m02AP16 SET TYPE = 'PAYMENT' " & strSqlRear & " AND Type = 'PAYV' ", vpConnStr)
            cls00Connection.UpdateData("UPDATE m02AP16 SET TYPE = 'JOURNAL' " & strSqlRear & " AND Type = 'JRNV' ", vpConnStr)

            cls00Connection.UpdateData("UPDATE m02AP16 SET TYPE = 'DISC' " & strSqlRear & " AND Type = 'ARDC' ", vpConnStr)

            ' Update Account Date Based On Sales Inv's SalesDate
            ' Copy Over
            cls00Connection.UpdateData("Update m02AP16 SET AccountDate = VoucherDate " & strSqlRear, vpConnStr)

            If Not IsDate(pCalPeriod) Then
                m02AP17_GetAging_year(pContactType, pCustCode, pCalPeriod)
            Else
                'm02AR34_GetAging_year_AsPerToday(pContactType, pCustCode, pCalPeriod)
            End If

            ' Get the Opening and the Outstanding amount for Open Ledger
            ' Initially, get the Aging then calculate the Balance of the each Doc for the period
            ' selected for printing
            ' Compute the BalanceO Based on Date,Type,Code
            Dim ds02AP16 As DataSet = Nothing, dt02AP16 As DataTable = Nothing, dr02AP16 As DataRow = Nothing
            Dim ds02Temp As DataSet = Nothing, dblBalance As Double,
                strPeriodB4 As String

            Dim ds02AP16Base As DataSet = Nothing, dt02AP16Base As DataTable = Nothing, dr02AP16Base As DataRow = Nothing
            Dim ds02TempBase As DataSet = Nothing, dblBalanceBase As Double,
                strPeriodB4Base As String

            'Get Opening Balance amt
            If Not IsDate(pCalPeriod) Then
                strPeriodB4 = Left(pCalPeriod, 4) & Format(Val(Right(pCalPeriod, 2)) - 1, "00")
            Else
                strPeriodB4 = Format(pCalPeriod, "yyyyMM")
            End If
            strSql = "SELECT BalanceO FROM m02AP16 " & strSqlRear & "AND CalPeriod <= '" & strPeriodB4 & "' "

            ds02Temp = cls00Connection.getDataSet(strSql, vpConnStr)
            If ds02Temp.Tables(0).Rows.Count > 0 Then
                dblBalance = Val(ds02Temp.Tables(0).Rows(0)!BalanceO & "")
            End If

            strSql = "SELECT * FROM m02AP16 " & strSqlRear & " ORDER BY code "
            ds02AP16 = cls00Connection.getDataSet(strSql, vpConnStr)

            If ds02AP16.Tables(0).Rows.Count > 0 Then
                dt02AP16 = ds02AP16.Tables(0)
                For Each dr02AP16 In dt02AP16.Rows
                    dblBalance = dblBalance + Val(dr02AP16!DEBITO & "") - Val(dr02AP16!CreditO & "")
                    strSql = "UPDATE m02AP16 SET BalanceO = " & Val(dblBalance) & " " _
                          & "WHERE VoucherNumber = '" & cls00Regional.String_Filter(dr02AP16!VoucherNumber & "") & "' " _
                          & "AND Code = " & dr02AP16!Code & " "
                    cls00Connection.UpdateData(strSql, vpConnStr)
                Next
            End If

            'Get Opening BalanceBase amt
            If Not IsDate(pCalPeriod) Then
                strPeriodB4Base = Left(pCalPeriod, 4) & Format(Val(Right(pCalPeriod, 2)) - 1, "00")
            Else
                strPeriodB4Base = Format(pCalPeriod, "yyyyMM")
            End If
            strSql = "SELECT BalanceBaseO FROM m02AP16 " & strSqlRear & "AND CalPeriod <= '" & strPeriodB4Base & "' "

            ds02TempBase = cls00Connection.getDataSet(strSql, vpConnStr)
            If ds02TempBase.Tables(0).Rows.Count > 0 Then
                dblBalanceBase = Val(ds02TempBase.Tables(0).Rows(0)!BalanceBaseO & "")
            End If

            strSql = "SELECT * FROM m02AP16 " & strSqlRear & " ORDER BY code "
            ds02AP16Base = cls00Connection.getDataSet(strSql, vpConnStr)

            If ds02AP16Base.Tables(0).Rows.Count > 0 Then
                dt02AP16Base = ds02AP16Base.Tables(0)
                For Each dr02AP16Base In dt02AP16Base.Rows
                    dblBalanceBase = dblBalanceBase + Val(dr02AP16Base!DEBITBaseO & "") - Val(dr02AP16Base!CreditBaseO & "")
                    strSql = "UPDATE m02AP16 SET BalanceBaseO = " & Val(dblBalanceBase) _
                          & " WHERE VoucherNumber = '" & cls00Regional.String_Filter(dr02AP16Base!VoucherNumber & "") & "' " _
                          & "AND Code = " & dr02AP16Base!Code & " "
                    cls00Connection.UpdateData(strSql, vpConnStr)
                Next
            End If

        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    Private Function m02AP17_InsertData(ByVal pContactType As String, ByVal pCustCode As String, ByVal pCalPeriod As String) As Boolean
        m02AP17_InsertData = False
        Try
            Dim strSqlSales As String = "SELECT SalesDate AS VoucherDate, DocType AS Type, VoucherNumber, (ValueOriginal + GstOriginal) AS DebitO, AppliedBase AS Amount, 0.00 AS CreditO, 0.00 AS BalanceO, (ValueBase + GstBase) AS DebitBaseO, 0.00 AS CreditBaseO, 0.00 AS BalanceBaseO, " &
                "ContactType,CustCode,CalendarPeriod AS CalPeriod,Comments,ReferenceYour,Currency,VoucherNumber AS RefDoc, '" & cls00Regional.String_Filter(vpStaffId) & "' AS EntryStaff " &
                "FROM m02Payable WHERE PostStatus='P' AND ContactType LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " &
                "AND CustCode LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " &
                "AND CalendarPeriod <= '" & pCalPeriod & "' " &
                "AND DocType IN('APIN','APCN') ORDER BY SalesDate, CalendarPeriod, VoucherNumber"

            Dim dsSales As DataSet = cls00Connection.getDataSet(strSqlSales)

            For i = 0 To RowCount(dsSales) - 1
                Dim strSqlRecv As String = "SELECT DISTINCT A.PaymentDate AS VoucherDate, 'PAYV' AS Type, B.VoucherNumber, 0.00 AS DebitO, SUM(A.AppliedBase) AS Amount, SUM(B.ValueOriginal + B.GstOriginal) AS CreditO, 0.00 AS BalanceO, 0.00 AS DebitBaseO, SUM(B.ValueBase + B.GstBase) AS CreditBaseO, 0.00 AS BalanceBaseO, " _
                    & " A.ContactTypeAcc AS ContactType, A.CustomerCodeAcc AS CustCode, A.CalendarPeriod AS CalPeriod, '' AS Comments, A.Cheque AS ReferenceYour, '" & vppCurrBase & "' AS Currency, B.RefType AS RefDoc, '" & cls00Regional.String_Filter(vpStaffId) & "' AS EntryStaff, A.Code " _
                    & " FROM m02Payv A, m02PayvDet B WHERE 1 = 1 AND A.VoucherNumber = B.VoucherNumber AND A.PostStatus='P' AND SubCode IN('APIN') AND A.ContactTypeAcc Like '" & cls00Regional.String_Filter(pContactType) & "%' " _
                    & " AND A.CustomerCodeAcc LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " _
                    & " AND A.CalendarPeriod < '" & pCalPeriod & "' " & " AND RefType = '" & GetDsValue(dsSales, "VoucherNumber", i) & "' " _
                    & " GROUP BY B.RefType,A.PaymentDate,B.VoucherNumber,A.ContactTypeAcc,A.CustomerCodeAcc,A.CalendarPeriod,A.Cheque, A.Code ORDER BY A.PaymentDate, A.CalendarPeriod, B.VoucherNumber "

                Dim dsRecv As DataSet = cls00Connection.getDataSet(strSqlRecv)

                Dim strSqlJrnv As String = "SELECT RefType FROM m02JrnvDet WHERE VoucherNumber " _
                        & " IN (SELECT VoucherNumber FROM m02JrnvDet WHERE RefType = '" & GetDsValue(dsSales, "VoucherNumber", i) & "' AND " _
                        & " VoucherNumber IN (SELECT VoucherNumber FROM m02Jrnv WHERE PostStatus = 'P' AND CalendarPeriod < '" & pCalPeriod & "')) " _
                        & " AND RefType <> '" & GetDsValue(dsSales, "VoucherNumber", i) & "' "
                Dim dsJrnv As DataSet = cls00Connection.getDataSet(strSqlJrnv)

                Dim lsARDC As New List(Of DataSet)
                Dim lsARCN As New List(Of DataSet)

                Dim tmpBalance As Decimal = Format2Value(GetDsValue(dsSales, "DebitBaseO", i))

                If RowCount(dsRecv) > 0 Then
                    For j = 0 To RowCount(dsRecv) - 1
                        Dim strSqlARDC As String = "SELECT DISTINCT A.SalesDate AS VoucherDate, A.DocType AS Type, A.VoucherNumber, 0.00 AS DebitO, SUM(A.AppliedBase) AS Amount, -SUM(B.ValueOriginal + B.GstOriginal) AS CreditO, 0.00 AS BalanceO, 0.00 as DebitBaseO, -SUM(B.ValueBase + B.GstBase) AS CreditBaseO, 0.00 AS BalanceBaseO," _
                            & "A.ContactType,A.CustCode,A.CalendarPeriod AS CalPeriod,'' AS Comments,A.ReferenceYour,A.Currency,B.MainRefCode AS RefDoc, '" & cls00Regional.String_Filter(vpStaffId) & "' AS EntryStaff " _
                            & " FROM m02Payable A, m02PayableDet B WHERE 1 = 1 AND A.VoucherNumber = B.VoucherNumber AND A.PostStatus = 'P' " _
                            & " AND A.CalendarPeriod < '" & pCalPeriod & "' AND A.SourceRef = '" & GetDsValue(dsRecv, "VoucherNumber", j) & "' AND A.SourceSQLID = '" & GetDsValue(dsRecv, "Code", j) & "' AND MainRefCode = '" & GetDsValue(dsSales, "VoucherNumber", i) & "' " _
                            & "GROUP BY A.SalesDate, A.DocType, A.VoucherNumber, A.ContactType,A.CustCode,A.CalendarPeriod,A.ReferenceYour,A.Currency,B.MainRefCode " _
                            & "ORDER BY A.SalesDate, A.CalendarPeriod, A.VoucherNumber"

                        Dim dsARDC As DataSet = cls00Connection.getDataSet(strSqlARDC)
                        lsARDC.Add(dsARDC)

                        tmpBalance = tmpBalance - CDec(GetDsValue(dsRecv, "CreditBaseO", j))

                        For k = 0 To RowCount(dsARDC) - 1
                            tmpBalance = tmpBalance - CDec(GetDsValue(dsARDC, "CreditBaseO", k))
                        Next

                    Next
                Else
                    For j = 0 To RowCount(dsJrnv) - 1
                        Dim strSqlARDC As String = "SELECT DISTINCT A.SalesDate AS VoucherDate, A.DocType AS Type, A.VoucherNumber, 0.00 AS DebitO, SUM(A.AppliedBase) AS Amount, -SUM(B.ValueOriginal + B.GstOriginal) AS CreditO, 0.00 AS BalanceO, 0.00 as DebitBaseO, -SUM(B.ValueBase + B.GstBase) AS CreditBaseO, 0.00 AS BalanceBaseO," _
                            & "A.ContactType,A.CustCode,A.CalendarPeriod AS CalPeriod,'' AS Comments,A.ReferenceYour,A.Currency,B.MainRefCode AS RefDoc, '" & cls00Regional.String_Filter(vpStaffId) & "' AS EntryStaff " _
                            & " FROM m02Payable A, m02PayableDet B WHERE 1 = 1 AND A.VoucherNumber = B.VoucherNumber AND A.PostStatus = 'P' " _
                            & " AND A.CalendarPeriod < '" & pCalPeriod & "' AND A.VoucherNumber = '" & GetDsValue(dsJrnv, "RefType", j) & "' " _
                            & "GROUP BY A.SalesDate, A.DocType, A.VoucherNumber, A.ContactType,A.CustCode,A.CalendarPeriod,A.ReferenceYour,A.Currency,B.MainRefCode " _
                            & "ORDER BY A.SalesDate, A.CalendarPeriod, A.VoucherNumber"

                        Dim dsARDC As DataSet = cls00Connection.getDataSet(strSqlARDC)
                        lsARDC.Add(dsARDC)

                        For k = 0 To RowCount(dsARDC) - 1
                            tmpBalance = tmpBalance - CDec(GetDsValue(dsARDC, "CreditBaseO", k))
                        Next

                    Next
                End If

                If tmpBalance <> 0 Then
                    Dim arrColumn() As String = {"VoucherDate", "Type", "VoucherNumber", "DebitO", "CreditO", "BalanceO", "DebitBaseO", "CreditBaseO", "BalanceBaseO", "ContactType", "CustCode", "CalPeriod", "Comments", "ReferenceYour", "Currency", "RefDoc", "EntryStaff", "Amount"}

                    Dim strColumn As String = String.Join(",", arrColumn)

                    Dim strSqlUpdate As String = "INSERT INTO m02AP16(" & strColumn & ") "

                    Dim strSalesValue As String = ""

                    If GetDsValue(dsSales, "Type", i).Equals("APCN") Then
                        dsSales.Tables(0).Rows(i)!CreditO = -dsSales.Tables(0).Rows(i)!DebitO
                        dsSales.Tables(0).Rows(i)!DebitO = 0.00

                        dsSales.Tables(0).Rows(i)!CreditBaseO = -dsSales.Tables(0).Rows(i)!DebitBaseO
                        dsSales.Tables(0).Rows(i)!DebitBaseO = 0.00
                    End If

                    For Each column In arrColumn
                        Select Case column
                            Case arrColumn(0)
                                strSalesValue = strSalesValue & " CONVERT(DATETIME, '" & GetDsValue(dsSales, column, i) & "',103),"
                            Case Else
                                strSalesValue = strSalesValue & "'" & cls00Regional.String_Filter(GetDsValue(dsSales, column, i)) & "',"
                        End Select
                    Next
                    strSalesValue = strSalesValue.Substring(0, strSalesValue.Length - 1)

                    Dim strSqUpdatelSales As String = strSqlUpdate & " VALUES (" & strSalesValue & ")"

                    cls00Connection.UpdateData(strSqUpdatelSales)

                    m02AP17_InsertData_RECV(GetDsValue(dsSales, "Type", i), dsRecv, lsARDC, lsARCN, dsJrnv)

                    dsRecv.Dispose()
                    dsJrnv.Dispose()
                    lsARDC.Clear()
                    lsARCN.Clear()

                    strSqlRecv = "SELECT DISTINCT A.PaymentDate AS VoucherDate, 'PAYV' AS Type, B.VoucherNumber, 0.00 AS DebitO, SUM(A.AppliedBase) AS Amount, SUM(B.ValueOriginal + B.GstOriginal) AS CreditO, 0.00 AS BalanceO, 0.00 AS DebitBaseO, SUM(B.ValueBase + B.GstBase) AS CreditBaseO, 0.00 AS BalanceBaseO, " _
                        & " A.ContactTypeAcc AS ContactType, A.CustomerCodeAcc AS CustCode, A.CalendarPeriod AS CalPeriod, '' AS Comments, A.Cheque AS ReferenceYour, '" & vppCurrBase & "' AS Currency, B.RefType AS RefDoc, '" & cls00Regional.String_Filter(vpStaffId) & "' AS EntryStaff, A.Code " _
                        & " FROM m02Payv A, m02PayvDet B WHERE 1 = 1 AND A.VoucherNumber = B.VoucherNumber AND A.PostStatus='P' AND SubCode IN('APIN') AND A.ContactTypeAcc Like '" & cls00Regional.String_Filter(pContactType) & "%' " _
                        & " AND A.CustomerCodeAcc LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " _
                        & " AND A.CalendarPeriod = '" & pCalPeriod & "' " & " AND RefType = '" & GetDsValue(dsSales, "VoucherNumber", i) & "' " _
                        & " GROUP BY B.RefType,A.PaymentDate,B.VoucherNumber,A.ContactTypeAcc,A.CustomerCodeAcc,A.CalendarPeriod,A.Cheque, A.Code ORDER BY A.PaymentDate, A.CalendarPeriod, B.VoucherNumber "

                    dsRecv = cls00Connection.getDataSet(strSqlRecv)

                    If RowCount(dsRecv) > 0 Then
                        For j = 0 To RowCount(dsRecv) - 1
                            Dim strSqlARDC As String = "SELECT DISTINCT A.SalesDate AS VoucherDate, A.DocType AS Type, A.VoucherNumber, 0.00 AS DebitO, SUM(A.AppliedBase) AS Amount, -SUM(B.ValueOriginal + B.GstOriginal) AS CreditO, 0.00 AS BalanceO, 0.00 as DebitBaseO, -SUM(B.ValueBase + B.GstBase) AS CreditBaseO, 0.00 AS BalanceBaseO," _
                           & "A.ContactType,A.CustCode,A.CalendarPeriod AS CalPeriod,'' AS Comments,A.ReferenceYour,A.Currency,B.MainRefCode AS RefDoc, '" & cls00Regional.String_Filter(vpStaffId) & "' AS EntryStaff " _
                           & " FROM m02Payable A, m02PayableDet B WHERE 1 = 1 AND A.VoucherNumber = B.VoucherNumber AND A.PostStatus = 'P' AND DocType = 'APDC' " _
                           & " AND A.CalendarPeriod <= '" & pCalPeriod & "' AND A.SourceRef = '" & GetDsValue(dsRecv, "VoucherNumber", j) & "' AND A.SourceSQLID = '" & GetDsValue(dsRecv, "Code", j) & "' AND MainRefCode = '" & GetDsValue(dsSales, "VoucherNumber", i) & "' " _
                           & "GROUP BY A.SalesDate, A.DocType, A.VoucherNumber, A.ContactType,A.CustCode,A.CalendarPeriod,A.ReferenceYour,A.Currency,B.MainRefCode " _
                           & "ORDER BY A.SalesDate, A.CalendarPeriod, A.VoucherNumber"

                            Dim dsARDC As DataSet = cls00Connection.getDataSet(strSqlARDC)
                            lsARDC.Add(dsARDC)

                        Next
                    Else
                        strSqlJrnv = "SELECT RefType FROM m02JrnvDet WHERE VoucherNumber " _
                            & " IN (SELECT VoucherNumber FROM m02JrnvDet WHERE RefType = '" & GetDsValue(dsSales, "VoucherNumber", i) & "' AND " _
                            & " VoucherNumber IN (SELECT VoucherNumber FROM m02Jrnv WHERE PostStatus = 'P' AND CalendarPeriod = '" & pCalPeriod & "')) " _
                            & " AND RefType <> '" & GetDsValue(dsSales, "VoucherNumber", i) & "' "
                        dsJrnv = cls00Connection.getDataSet(strSqlJrnv)

                        For j = 0 To RowCount(dsJrnv) - 1
                            Dim strSqlARDC As String = "SELECT DISTINCT A.SalesDate AS VoucherDate, A.DocType AS Type, A.VoucherNumber, 0.00 AS DebitO, SUM(A.AppliedBase) AS Amount, -SUM(B.ValueOriginal + B.GstOriginal) AS CreditO, 0.00 AS BalanceO, 0.00 as DebitBaseO, -SUM(B.ValueBase + B.GstBase) AS CreditBaseO, 0.00 AS BalanceBaseO," _
                                & "A.ContactType,A.CustCode,A.CalendarPeriod AS CalPeriod,'' AS Comments,A.ReferenceYour,A.Currency,B.MainRefCode AS RefDoc, '" & cls00Regional.String_Filter(vpStaffId) & "' AS EntryStaff " _
                                & " FROM m02Payable A, m02PayableDet B WHERE 1 = 1 AND A.VoucherNumber = B.VoucherNumber AND A.PostStatus = 'P' AND DocType = 'APDC' " _
                                & " AND A.CalendarPeriod <= '" & pCalPeriod & "' AND A.VoucherNumber = '" & GetDsValue(dsJrnv, "RefType", j) & "' " _
                                & "GROUP BY A.SalesDate, A.DocType, A.VoucherNumber, A.ContactType,A.CustCode,A.CalendarPeriod,A.ReferenceYour,A.Currency,B.MainRefCode " _
                                & "ORDER BY A.SalesDate, A.CalendarPeriod, A.VoucherNumber"

                            Dim dsARDC As DataSet = cls00Connection.getDataSet(strSqlARDC)
                            lsARDC.Add(dsARDC)

                        Next

                    End If

                    m02AP17_InsertData_RECV(GetDsValue(dsSales, "Type", i), dsRecv, lsARDC, lsARCN, dsJrnv)
                End If
            Next

            m02AP17_InsertData = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    'Private Function m02AP17_InsertData_AsPerToday(ByVal pContactType As String, ByVal pCustCode As String, ByVal pCalPeriod As String) As Boolean
    '    m02AP17_InsertData_AsPerToday = False
    '    Try
    '        Dim strSqlSales As String = "SELECT SalesDate AS VoucherDate, DocType AS Type, VoucherNumber, (ValueOriginal + GstOriginal) AS DebitO, AppliedBase AS Amount, 0.00 AS CreditO, 0.00 AS BalanceO, (ValueBase + GstBase) AS DebitBaseO, 0.00 AS CreditBaseO, 0.00 AS BalanceBaseO, " &
    '            "ContactType,CustCode,CalendarPeriod AS CalPeriod,Comments,ReferenceYour,Currency,VoucherNumber AS RefDoc, '" & cls00Regional.String_Filter(vpStaffId) & "' AS EntryStaff " &
    '            "FROM m02Sales WHERE PostStatus='P' AND ContactType LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " &
    '            "AND CustCode LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " &
    '            "AND SalesDate <= convert(date,'" & pCalPeriod & "',103) " &
    '            "AND DocType IN('ARIN', 'ARDN','ARCN') ORDER BY SalesDate, CalendarPeriod, VoucherNumber"

    '        Dim dsSales As DataSet = cls00Connection.getDataSet(strSqlSales)

    '        For i = 0 To RowCount(dsSales) - 1
    '            Dim strSqlRecv As String = "SELECT DISTINCT A.ReceiptDate AS VoucherDate, 'RECV' AS Type, B.VoucherNumber, 0.00 AS DebitO, SUM(A.AppliedBase) AS Amount, SUM(B.ValueOriginal + B.GstOriginal) AS CreditO, 0.00 AS BalanceO, 0.00 AS DebitBaseO, SUM(B.ValueBase + B.GstBase) AS CreditBaseO, 0.00 AS BalanceBaseO, " _
    '                & " A.ContactTypeAcc AS ContactType, A.CustomerCodeAcc AS CustCode, A.CalendarPeriod AS CalPeriod, '' AS Comments, A.Cheque AS ReferenceYour, '" & vppCurrBase & "' AS Currency, B.RefType AS RefDoc, '" & cls00Regional.String_Filter(vpStaffId) & "' AS EntryStaff, A.Code " _
    '                & " FROM m02Recv A, m02RecvDet B WHERE 1 = 1 AND A.VoucherNumber = B.VoucherNumber AND A.PostStatus='P' AND SubCode IN('ARIN', 'ARLD') AND A.ContactTypeAcc Like '" & cls00Regional.String_Filter(pContactType) & "%' " _
    '                & " AND A.CustomerCodeAcc LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " _
    '                & " AND A.ReceiptDate < convert(date,'" & pCalPeriod & "',103) " & " AND RefType = '" & GetDsValue(dsSales, "VoucherNumber", i) & "' " _
    '                & " GROUP BY B.RefType,A.ReceiptDate,B.VoucherNumber,A.ContactTypeAcc,A.CustomerCodeAcc,A.CalendarPeriod,A.Cheque, A.Code ORDER BY A.ReceiptDate, A.CalendarPeriod, B.VoucherNumber "

    '            Dim dsRecv As DataSet = cls00Connection.getDataSet(strSqlRecv)

    '            Dim strSqlJrnv As String = "SELECT RefType FROM m02JrnvDet WHERE VoucherNumber " _
    '                    & " IN (SELECT VoucherNumber FROM m02JrnvDet WHERE RefType = '" & GetDsValue(dsSales, "VoucherNumber", i) & "' AND " _
    '                    & " VoucherNumber IN (SELECT VoucherNumber FROM m02Jrnv WHERE PostStatus = 'P' AND JournalDate < convert(date,'" & pCalPeriod & "',103))) " _
    '                    & " AND RefType <> '" & GetDsValue(dsSales, "VoucherNumber", i) & "' "
    '            Dim dsJrnv As DataSet = cls00Connection.getDataSet(strSqlJrnv)

    '            Dim lsARDC As New List(Of DataSet)
    '            Dim lsARCN As New List(Of DataSet)

    '            Dim tmpBalance As Decimal = Format2Value(GetDsValue(dsSales, "DebitBaseO", i))

    '            If RowCount(dsRecv) > 0 Then
    '                For j = 0 To RowCount(dsRecv) - 1
    '                    Dim strSqlARDC As String = "SELECT DISTINCT A.SalesDate AS VoucherDate, A.DocType AS Type, A.VoucherNumber, 0.00 AS DebitO, SUM(A.AppliedBase) AS Amount, -SUM(B.ValueOriginal + B.GstOriginal) AS CreditO, 0.00 AS BalanceO, 0.00 as DebitBaseO, -SUM(B.ValueBase + B.GstBase) AS CreditBaseO, 0.00 AS BalanceBaseO," _
    '                        & "A.ContactType,A.CustCode,A.CalendarPeriod AS CalPeriod,'' AS Comments,A.ReferenceYour,A.Currency,B.MainRefCode AS RefDoc, '" & cls00Regional.String_Filter(vpStaffId) & "' AS EntryStaff " _
    '                        & " FROM m02Sales A, m02SalesDet B WHERE 1 = 1 AND A.VoucherNumber = B.VoucherNumber AND A.Source = 'REDC' AND A.PostStatus = 'P' AND DocType = 'ARDC' " _
    '                        & " AND A.SalesDate < convert(date,'" & pCalPeriod & "',103) AND A.SourceRef = '" & GetDsValue(dsRecv, "VoucherNumber", j) & "' AND A.SourceSQLID = '" & GetDsValue(dsRecv, "Code", j) & "' AND MainRefCode = '" & GetDsValue(dsSales, "VoucherNumber", i) & "' " _
    '                        & "GROUP BY A.SalesDate, A.DocType, A.VoucherNumber, A.ContactType,A.CustCode,A.CalendarPeriod,A.ReferenceYour,A.Currency,B.MainRefCode " _
    '                        & "ORDER BY A.SalesDate, A.CalendarPeriod, A.VoucherNumber"

    '                    Dim dsARDC As DataSet = cls00Connection.getDataSet(strSqlARDC)
    '                    lsARDC.Add(dsARDC)

    '                    tmpBalance = tmpBalance - Format2Value(GetDsValue(dsRecv, "CreditBaseO", j))

    '                    For k = 0 To RowCount(dsARDC) - 1
    '                        tmpBalance = tmpBalance - Format2Value(GetDsValue(dsARDC, "CreditBaseO", k))
    '                    Next

    '                Next
    '            Else
    '                For j = 0 To RowCount(dsJrnv) - 1
    '                    Dim strSqlARDC As String = "SELECT DISTINCT A.SalesDate AS VoucherDate, A.DocType AS Type, A.VoucherNumber, 0.00 AS DebitO, SUM(A.AppliedBase) AS Amount, -SUM(B.ValueOriginal + B.GstOriginal) AS CreditO, 0.00 AS BalanceO, 0.00 as DebitBaseO, -SUM(B.ValueBase + B.GstBase) AS CreditBaseO, 0.00 AS BalanceBaseO," _
    '                        & "A.ContactType,A.CustCode,A.CalendarPeriod AS CalPeriod,'' AS Comments,A.ReferenceYour,A.Currency,B.MainRefCode AS RefDoc, '" & cls00Regional.String_Filter(vpStaffId) & "' AS EntryStaff " _
    '                        & " FROM m02Sales A, m02SalesDet B WHERE 1 = 1 AND A.VoucherNumber = B.VoucherNumber AND A.Source = 'REDC' AND A.PostStatus = 'P' AND DocType = 'ARDC' " _
    '                        & " AND A.SalesDate < convert(date,'" & pCalPeriod & "',103) AND A.VoucherNumber = '" & GetDsValue(dsJrnv, "RefType", j) & "' " _
    '                        & "GROUP BY A.SalesDate, A.DocType, A.VoucherNumber, A.ContactType,A.CustCode,A.CalendarPeriod,A.ReferenceYour,A.Currency,B.MainRefCode " _
    '                        & "ORDER BY A.SalesDate, A.CalendarPeriod, A.VoucherNumber"

    '                    Dim dsARDC As DataSet = cls00Connection.getDataSet(strSqlARDC)
    '                    lsARDC.Add(dsARDC)

    '                    For k = 0 To RowCount(dsARDC) - 1
    '                        tmpBalance = tmpBalance - Format2Value(GetDsValue(dsARDC, "CreditBaseO", k))
    '                    Next

    '                Next
    '            End If

    '            If tmpBalance <> 0 Then
    '                Dim arrColumn() As String = {"VoucherDate", "Type", "VoucherNumber", "DebitO", "CreditO", "BalanceO", "DebitBaseO", "CreditBaseO", "BalanceBaseO", "ContactType", "CustCode", "CalPeriod", "Comments", "ReferenceYour", "Currency", "RefDoc", "EntryStaff", "Amount"}

    '                Dim strColumn As String = String.Join(",", arrColumn)

    '                Dim strSqlUpdate As String = "INSERT INTO m02AR29(" & strColumn & ") "

    '                Dim strSalesValue As String = ""

    '                If GetDsValue(dsSales, "Type", i).Equals("ARCN") Then
    '                    dsSales.Tables(0).Rows(i)!CreditO = -dsSales.Tables(0).Rows(i)!DebitO
    '                    dsSales.Tables(0).Rows(i)!DebitO = 0.00

    '                    dsSales.Tables(0).Rows(i)!CreditBaseO = -dsSales.Tables(0).Rows(i)!DebitBaseO
    '                    dsSales.Tables(0).Rows(i)!DebitBaseO = 0.00
    '                End If

    '                For Each column In arrColumn
    '                    Select Case column
    '                        Case arrColumn(0)
    '                            strSalesValue = strSalesValue & " CONVERT(DATETIME, '" & GetDsValue(dsSales, column, i) & "',103),"
    '                        Case Else
    '                            strSalesValue = strSalesValue & "'" & cls00Regional.String_Filter(GetDsValue(dsSales, column, i)) & "',"
    '                    End Select
    '                Next
    '                strSalesValue = strSalesValue.Substring(0, strSalesValue.Length - 1)

    '                Dim strSqUpdatelSales As String = strSqlUpdate & " VALUES (" & strSalesValue & ")"

    '                cls00Connection.UpdateData(strSqUpdatelSales)

    '                m02AP17_InsertData_RECV(GetDsValue(dsSales, "Type", i), dsRecv, lsARDC, lsARCN, dsJrnv)

    '                dsRecv.Dispose()
    '                dsJrnv.Dispose()
    '                lsARDC.Clear()
    '                lsARCN.Clear()

    '                strSqlRecv = "SELECT DISTINCT A.ReceiptDate AS VoucherDate, 'RECV' AS Type, B.VoucherNumber, 0.00 AS DebitO, SUM(A.AppliedBase) AS Amount, SUM(B.ValueOriginal + B.GstOriginal) AS CreditO, 0.00 AS BalanceO, 0.00 AS DebitBaseO, SUM(B.ValueBase + B.GstBase) AS CreditBaseO, 0.00 AS BalanceBaseO, " _
    '                    & " A.ContactTypeAcc AS ContactType, A.CustomerCodeAcc AS CustCode, A.CalendarPeriod AS CalPeriod, '' AS Comments, A.Cheque AS ReferenceYour, '" & vppCurrBase & "' AS Currency, B.RefType AS RefDoc, '" & cls00Regional.String_Filter(vpStaffId) & "' AS EntryStaff, A.Code " _
    '                    & " FROM m02Recv A, m02RecvDet B WHERE 1 = 1 AND A.VoucherNumber = B.VoucherNumber AND A.PostStatus='P' AND SubCode IN('ARIN', 'ARLD') AND A.ContactTypeAcc Like '" & cls00Regional.String_Filter(pContactType) & "%' " _
    '                    & " AND A.CustomerCodeAcc LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " _
    '                    & " AND A.ReceiptDate = convert(date,'" & pCalPeriod & "',103) " & " AND RefType = '" & GetDsValue(dsSales, "VoucherNumber", i) & "' " _
    '                    & " GROUP BY B.RefType,A.ReceiptDate,B.VoucherNumber,A.ContactTypeAcc,A.CustomerCodeAcc,A.CalendarPeriod,A.Cheque, A.Code ORDER BY A.ReceiptDate, A.CalendarPeriod, B.VoucherNumber "

    '                dsRecv = cls00Connection.getDataSet(strSqlRecv)

    '                If RowCount(dsRecv) > 0 Then
    '                    For j = 0 To RowCount(dsRecv) - 1
    '                        Dim strSqlARDC As String = "SELECT DISTINCT A.SalesDate AS VoucherDate, A.DocType AS Type, A.VoucherNumber, 0.00 AS DebitO, SUM(A.AppliedBase) AS Amount, -SUM(B.ValueOriginal + B.GstOriginal) AS CreditO, 0.00 AS BalanceO, 0.00 as DebitBaseO, -SUM(B.ValueBase + B.GstBase) AS CreditBaseO, 0.00 AS BalanceBaseO," _
    '                       & "A.ContactType,A.CustCode,A.CalendarPeriod AS CalPeriod,'' AS Comments,A.ReferenceYour,A.Currency,B.MainRefCode AS RefDoc, '" & cls00Regional.String_Filter(vpStaffId) & "' AS EntryStaff " _
    '                       & " FROM m02Sales A, m02SalesDet B WHERE 1 = 1 AND A.VoucherNumber = B.VoucherNumber AND A.Source = 'REDC' AND A.PostStatus = 'P' AND DocType = 'ARDC' " _
    '                       & " AND A.SalesDate <= convert(date,'" & pCalPeriod & "',103) AND A.SourceRef = '" & GetDsValue(dsRecv, "VoucherNumber", j) & "' AND A.SourceSQLID = '" & GetDsValue(dsRecv, "Code", j) & "' AND MainRefCode = '" & GetDsValue(dsSales, "VoucherNumber", i) & "' " _
    '                       & "GROUP BY A.SalesDate, A.DocType, A.VoucherNumber, A.ContactType,A.CustCode,A.CalendarPeriod,A.ReferenceYour,A.Currency,B.MainRefCode " _
    '                       & "ORDER BY A.SalesDate, A.CalendarPeriod, A.VoucherNumber"

    '                        Dim dsARDC As DataSet = cls00Connection.getDataSet(strSqlARDC)
    '                        lsARDC.Add(dsARDC)

    '                    Next
    '                Else
    '                    strSqlJrnv = "SELECT RefType FROM m02JrnvDet WHERE VoucherNumber " _
    '                        & " IN (SELECT VoucherNumber FROM m02JrnvDet WHERE RefType = '" & GetDsValue(dsSales, "VoucherNumber", i) & "' AND " _
    '                        & " VoucherNumber IN (SELECT VoucherNumber FROM m02Jrnv WHERE PostStatus = 'P' AND JournalDate = convert(date,'" & pCalPeriod & "',103))) " _
    '                        & " AND RefType <> '" & GetDsValue(dsSales, "VoucherNumber", i) & "' "
    '                    dsJrnv = cls00Connection.getDataSet(strSqlJrnv)

    '                    For j = 0 To RowCount(dsJrnv) - 1
    '                        Dim strSqlARDC As String = "SELECT DISTINCT A.SalesDate AS VoucherDate, A.DocType AS Type, A.VoucherNumber, 0.00 AS DebitO, SUM(A.AppliedBase) AS Amount, -SUM(B.ValueOriginal + B.GstOriginal) AS CreditO, 0.00 AS BalanceO, 0.00 as DebitBaseO, -SUM(B.ValueBase + B.GstBase) AS CreditBaseO, 0.00 AS BalanceBaseO," _
    '                            & "A.ContactType,A.CustCode,A.CalendarPeriod AS CalPeriod,'' AS Comments,A.ReferenceYour,A.Currency,B.MainRefCode AS RefDoc, '" & cls00Regional.String_Filter(vpStaffId) & "' AS EntryStaff " _
    '                            & " FROM m02Sales A, m02SalesDet B WHERE 1 = 1 AND A.VoucherNumber = B.VoucherNumber AND A.Source = 'REDC' AND A.PostStatus = 'P' AND DocType = 'ARDC' " _
    '                            & " AND A.SalesDate <= convert(date,'" & pCalPeriod & "',103) AND A.VoucherNumber = '" & GetDsValue(dsJrnv, "RefType", j) & "' " _
    '                            & "GROUP BY A.SalesDate, A.DocType, A.VoucherNumber, A.ContactType,A.CustCode,A.CalendarPeriod,A.ReferenceYour,A.Currency,B.MainRefCode " _
    '                            & "ORDER BY A.SalesDate, A.CalendarPeriod, A.VoucherNumber"

    '                        Dim dsARDC As DataSet = cls00Connection.getDataSet(strSqlARDC)
    '                        lsARDC.Add(dsARDC)
    '                    Next
    '                End If
    '                m02AP17_InsertData_RECV(GetDsValue(dsSales, "Type", i), dsRecv, lsARDC, lsARCN, dsJrnv)
    '            End If
    '        Next
    '        m02AP17_InsertData_AsPerToday = True
    '    Catch ex As Exception
    '        Throw ex
    '    End Try
    'End Function

    Private Function m02AP17_InsertData_RECV(ByVal pSalesDocType As String, ByVal pDSRecv As DataSet, ByVal pLSARDC As List(Of DataSet), ByVal pLSARCN As List(Of DataSet), ByVal pDSJrnv As DataSet) As Boolean
        m02AP17_InsertData_RECV = False
        Try
            If RowCount(pDSRecv) > 0 Then
                For i = 0 To RowCount(pDSRecv) - 1
                    m02AP17_InsertData_Det(pDSRecv, i)
                    For j = 0 To RowCount(pLSARDC(i)) - 1
                        m02AP17_InsertData_Det(pLSARDC(i), j)
                    Next
                Next
            Else
                For i = 0 To RowCount(pDSJrnv) - 1
                    For j = 0 To RowCount(pLSARDC(i)) - 1
                        m02AP17_InsertData_Det(pLSARDC(i), j)
                    Next
                Next
            End If
            m02AP17_InsertData_RECV = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Private Function m02AP17_InsertData_Det(ByVal pDS As DataSet, ByVal pIndex As Integer) As Boolean
        m02AP17_InsertData_Det = False
        Try
            Dim arrColumn() As String = {"VoucherDate", "Type", "VoucherNumber", "DebitO", "CreditO", "BalanceO", "DebitBaseO", "CreditBaseO", "BalanceBaseO", "ContactType", "CustCode", "CalPeriod", "Comments", "ReferenceYour", "Currency", "RefDoc", "EntryStaff", "Amount"}

            Dim strColumn As String = String.Join(",", arrColumn)

            Dim strSqlUpdate As String = "INSERT INTO m02AP16(" & strColumn & ") "

            If GetDsValue(pDS, "Type", pIndex).Equals("PAYV") Then
                If Val(GetDsValue(pDS, "CreditO", pIndex)) < 0 Then
                    pDS.Tables(0).Rows(pIndex)!DebitO = -pDS.Tables(0).Rows(pIndex)!CreditO
                    pDS.Tables(0).Rows(pIndex)!CreditO = 0.00

                    pDS.Tables(0).Rows(pIndex)!DebitBaseO = -pDS.Tables(0).Rows(pIndex)!CreditBaseO
                    pDS.Tables(0).Rows(pIndex)!CreditBaseO = 0.00
                End If
            End If

            Dim strValue As String = ""
            For Each column In arrColumn
                Select Case column
                    Case arrColumn(0)
                        strValue = strValue & " CONVERT(DATETIME, '" & GetDsValue(pDS, column, pIndex) & "',103),"
                    Case Else
                        strValue = strValue & "'" & GetDsValue(pDS, column, pIndex) & "',"
                End Select
            Next
            strValue = strValue.Substring(0, strValue.Length - 1)

            Dim strSqUpdatel As String = strSqlUpdate & " VALUES (" & strValue & ")"

            cls00Connection.UpdateData(strSqUpdatel)

            m02AP17_InsertData_Det = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Private Sub m02AP17_GetAging_year(ByVal pContactType As String, ByVal pCustCode As String, ByVal pCalPeriod As String)
        Dim dblDebitBase As Double
        Dim dblDebitBase30 As Double, dblDebitBase60 As Double, dblDebitBase90 As Double, dblDebitBase120 As Double, dblDebitBase150 As Double
        Dim dblDebitBase180 As Double, dblDebitBase210 As Double, dblDebitBase240 As Double, dblDebitBase270 As Double, dblDebitBase300 As Double
        Dim dblDebitBase330 As Double, dblDebitBase360 As Double, dblDebitBase361 As Double

        dblDebitBase = 0
        dblDebitBase30 = 0
        dblDebitBase60 = 0
        dblDebitBase90 = 0
        dblDebitBase120 = 0
        dblDebitBase150 = 0
        dblDebitBase180 = 0
        dblDebitBase210 = 0
        dblDebitBase240 = 0
        dblDebitBase270 = 0
        dblDebitBase300 = 0
        dblDebitBase330 = 0
        dblDebitBase360 = 0
        dblDebitBase361 = 0

        Dim yr As String = Left(pCalPeriod, 4)
        Dim Mt = Mid(pCalPeriod, 5, 2)

        Dim ConvertDate As Date = Format(DateSerial(yr, Mt, "01"), "yyyy-MM-dd")

        Dim LastDayOfMonth As Date = ConvertDate.Date.AddMonths(1).AddDays(-1)
        Dim DateString As String = Format(LastDayOfMonth, "yyyy-MM-dd")
        Dim dsTemp As DataSet = Nothing, strSql As String
        strSql = " WHERE ValueBase+GstBase-PeriodPaid-PeriodDebit <> 0 and " &
                " ContactType = '" & cls00Regional.String_Filter(pContactType) & "' AND " &
                " CustCode = '" & cls00Regional.String_Filter(pCustCode) & "' and PostStatus ='P' " &
                " group by CustCode , datediff(month,'" & DateString & "', SalesDate) "

        Dim strSql2 As String = " WHERE " &
        " ContactType = '" & cls00Regional.String_Filter(pContactType) & "' AND " &
        " CustCode = '" & cls00Regional.String_Filter(pCustCode) & "' " &
        "  "

        ' PeriodDebit 
        dsTemp = cls00Connection.getDataSet("Select CustCode , datediff(month,'" & DateString & "', SalesDate) As CalMonth  , SUM(ValueBase+GstBase-PeriodPaid-PeriodDebit) as Bal from m02Payable " & strSql, vpConnStr)
        If RowCount(dsTemp) > 0 Then
            For i = 0 To RowCount(dsTemp) - 1
                Select Case Val(GetDsValue(dsTemp, "CalMonth", i))
                    Case 0
                        dblDebitBase30 = Val(GetDsValue(dsTemp, "Bal", i))
                    Case -1
                        dblDebitBase60 = Val(GetDsValue(dsTemp, "Bal", i))
                    Case -2
                        dblDebitBase90 = Val(GetDsValue(dsTemp, "Bal", i))
                    Case -3
                        dblDebitBase120 = Val(GetDsValue(dsTemp, "Bal", i))
                    Case -4
                        dblDebitBase150 = Val(GetDsValue(dsTemp, "Bal", i))
                    Case -5
                        dblDebitBase180 = Val(GetDsValue(dsTemp, "Bal", i))
                    Case -6
                        dblDebitBase210 = Val(GetDsValue(dsTemp, "Bal", i))
                    Case -7
                        dblDebitBase240 = Val(GetDsValue(dsTemp, "Bal", i))
                    Case -8
                        dblDebitBase270 = Val(GetDsValue(dsTemp, "Bal", i))
                    Case -9
                        dblDebitBase300 = Val(GetDsValue(dsTemp, "Bal", i))
                    Case -10
                        dblDebitBase330 = Val(GetDsValue(dsTemp, "Bal", i))
                    Case -11
                        dblDebitBase360 = Val(GetDsValue(dsTemp, "Bal", i))
                    Case Is <= -12
                        dblDebitBase361 = dblDebitBase361 + Val(GetDsValue(dsTemp, "Bal", i))
                End Select
            Next
        End If

        cls00Connection.UpdateData("UPDATE m02AP16 SET  " &
                                   "DebitBase30  = " & dblDebitBase30 &
                                   ",DebitBase60  = " & dblDebitBase60 &
                                   ",DebitBase90  = " & dblDebitBase90 &
                                   ",DebitBase120 = " & dblDebitBase120 &
                                   ",DebitBase150 = " & dblDebitBase150 &
                                   ",DebitBase180 = " & dblDebitBase180 &
                                   ",DebitBase210 = " & dblDebitBase210 &
                                   ",DebitBase240 = " & dblDebitBase240 &
                                   ",DebitBase270 = " & dblDebitBase270 &
                                   ",DebitBase300 = " & dblDebitBase300 &
                                   ",DebitBase330 = " & dblDebitBase330 &
                                   ",DebitBase360 = " & dblDebitBase360 &
                                   ",DebitBase360Greater = " & dblDebitBase361 & strSql2, vpConnStr)
    End Sub

    Public Function pCalcAgingYear(ByVal pCalPeriod As String, ByVal pIntMonth As Integer) As String
        If pIntMonth < 0 Or pIntMonth > 12 Then
            pCalcAgingYear = pCalPeriod
            Exit Function
        End If

        If Val(Right(pCalPeriod, 2)) - pIntMonth <= 0 Then
            pCalcAgingYear = Format(Val(Left(pCalPeriod, 4)) - 1, "0000") &
                             Format(Val(Right(pCalPeriod, 2)) - pIntMonth + 12, "00")
        Else
            pCalcAgingYear = Format(Val(Left(pCalPeriod, 4)), "0000") &
                             Format(Val(Right(pCalPeriod, 2)) - pIntMonth, "00")
        End If
    End Function

    Public Function m02Payable_CheckMESforIM(ByVal pVoucherNumber As String) As Boolean
        m02Payable_CheckMESforIM = True
        Dim dsTmp As DataSet = cls00Connection.getDataSet("select * from m02PayableDet where VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "'" &
                                                          " And SubTaxCode='IM' ")
        If RowCount(dsTmp) > 0 Then
            dsTmp.Clear()
            dsTmp = cls00Connection.getDataSet("select * from m02MES where VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "'")
            If RowCount(dsTmp) <= 0 Then
                m02Payable_CheckMESforIM = False
            End If
        End If

        dsTmp.Clear()
        dsTmp.Dispose()
    End Function

    Private Sub m02Payable_UpdateHPIN(ByVal pAction As String, ByVal pHP_AC As String, ByVal pVoucherNumber As String)
        If pAction.ToUpper = "U" Then
            cls00Connection.UpdateDataZW("UPDATE HpMast01 SET GSTPayableNo='" & cls00Regional.String_Filter(pVoucherNumber) & "' WHERE HP_AC='" & cls00Regional.String_Filter(pHP_AC) & "'")
        End If

    End Sub

    Public Sub GetOutstandingBalanceValue(ByVal pVoucherNumber As String, ByRef pBalOriginal As Decimal, ByRef pBalBased As Decimal, Optional ByVal pPayvDetCode As Decimal = 0, Optional ByVal pJrnvDetCode As Decimal = 0)
        pBalOriginal = 0
        pBalBased = 0

        Dim strExcludePayv As String = ""
        Dim strExcludeJrnv As String = ""

        If pPayvDetCode <> 0 Then
            strExcludePayv = " And A.Code<>" & pPayvDetCode
        End If

        If pJrnvDetCode <> 0 Then
            strExcludeJrnv = " And A.Code<>" & pJrnvDetCode
        End If

        Dim strSql As String = " SELECT AppliedBase-PaymentBase-DebitBase" &
                        " - IsNull((SELECT SUM(A.AppliedBase) FROM m02PayvDet A Inner Join m02Payv B ON A.VoucherNumber=B.VoucherNumber WHERE A.SubCode='APIN' AND A.RefType=m02Payable.VoucherNumber AND B.PostStatus='O' " & strExcludePayv & "), 0) " &
                        " - IsNull((SELECT SUM(A.DebitBase) FROM m02JrnvDet A Inner Join m02Jrnv B ON A.VoucherNumber=B.VoucherNumber WHERE A.Sub='APIN' AND A.RefType=m02Payable.VoucherNumber AND B.PostStatus='O' " & strExcludeJrnv & "), 0) As AppliedBalBased, " &
                        " AppliedOriginal-PaymentOriginal-DebitOriginal " &
                        " - IsNull((SELECT SUM(A.AppliedOriginal) FROM m02PayvDet A Inner Join m02Payv B ON A.VoucherNumber=B.VoucherNumber WHERE A.SubCode='APIN' AND A.RefType=m02Payable.VoucherNumber AND B.PostStatus='O' " & strExcludePayv & "), 0) " &
                        " - IsNull((SELECT SUM(A.DebitOriginal) FROM m02JrnvDet A Inner Join m02Jrnv B ON A.VoucherNumber=B.VoucherNumber WHERE A.Sub='APIN' AND A.RefType=m02Payable.VoucherNumber AND B.PostStatus='O' " & strExcludeJrnv & "), 0) As AppliedBalOriginal " &
                        " FROM m02Payable WHERE VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "'"

        Dim dsTmp As DataSet = cls00Connection.getDataSet(strSql)
        If RowCount(dsTmp) > 0 Then
            pBalOriginal = Val(GetDsValue(dsTmp, "AppliedBalOriginal"))
            pBalBased = Val(GetDsValue(dsTmp, "AppliedBalBased"))
        End If

        dsTmp.Clear()
        dsTmp.Dispose()

    End Sub
    Public Sub GenerateQuickPayment(ByVal pMpInvAmount As Dictionary(Of Decimal, Decimal), ByVal pReceiptDate As String, ByVal pPaymentType As String, ByVal pBankID As String, ByVal pChequeRef As String,
                                    ByVal pChequeAmt As Decimal, ByVal pChequeCurrency As String, ByVal pComments As String, ByVal pBCIncludeBankCharge As Boolean, ByVal pBCIncludeGST As Boolean,
                                    ByVal pBankChargePct As Decimal, ByVal pBCRefType As String, Optional ByVal pPrintReceipt As Boolean = False, Optional ByVal pSourceRef As String = "")

        Dim ds02Sales As DataSet = cls00Connection.getDataSet("SELECT * FROM m02payable WHERE Code In (" & String.Join(",", pMpInvAmount.Keys.ToArray()) & ")")
        If RowCount(ds02Sales) <= 0 Then Exit Sub

        Dim intSqlCode As Integer = cls02Payv.InitSqlCode("m02payv", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
        If intSqlCode = 0 Then Exit Sub
        Dim recvCode As Integer = intSqlCode
        pPaymentType = Strings.Left(cls00Regional.String_Filter(pPaymentType), 20)
        pBankID = Strings.Left(cls00Regional.String_Filter(pBankID), 10)
        pChequeRef = Strings.Left(cls00Regional.String_Filter(pChequeRef), 20)
        Dim contactType As String = Strings.Left(cls00Regional.String_Filter(GetDsValue(ds02Sales, "ContactType")), 10)
        Dim custCode As String = Strings.Left(cls00Regional.String_Filter(GetDsValue(ds02Sales, "CustCode")), 25)
        Dim custName As String = Strings.Left(cls00Regional.String_Filter(GetDsValue(ds02Sales, "custName")), 100)
        Dim calendarPeriod As String = ""
        Dim glPeriod As String = ""
        Dim Addr1 As String = "", Addr2 As String = "", Addr3 As String = "", Addr4 As String = ""

        If vppPeriodCurrent = "" Then
            calendarPeriod = cls00Regional.Period_Calendar(pReceiptDate)
        Else
            calendarPeriod = vppPeriodCurrent
        End If
        If calendarPeriod <> "" Then glPeriod = cls00Regional.Period_Accounting(calendarPeriod)

        If contactType <> "STAFF" Then
            Dim dsContactMaster As DataSet = cls00Connection.getDataSet("select * from m03ContactMaster where ContID ='" & cls00Regional.String_Filter(custCode) & "' And ContType ='" & cls00Regional.String_Filter(contactType) & "'")
            If RowCount(dsContactMaster) > 0 Then
                Addr1 = GetDsValue(dsContactMaster, "ContBILLAddress1")
                Addr2 = GetDsValue(dsContactMaster, "ContBILLStreet")
                Addr3 = GetDsValue(dsContactMaster, "ContBILLBuilding")
                Addr4 = GetDsValue(dsContactMaster, "ContBILLCountry") & "  " & GetDsValue(dsContactMaster, "ContBILLPostal")
            End If
            dsContactMaster.Clear()
            dsContactMaster.Dispose()
        Else
            Dim dsStaff As DataSet = cls00Connection.getDataSet("select * from m03Staff where StaffId='" & cls00Regional.String_Filter(custCode) & "'")
            If RowCount(dsStaff) > 0 Then
                Addr1 = GetDsValue(dsStaff, "Address1")
                Addr1 = GetDsValue(dsStaff, "AddStreet")
                Addr3 = GetDsValue(dsStaff, "AddBuilding")
                Addr4 = GetDsValue(dsStaff, "AddCountry") & "  " & GetDsValue(dsStaff, "AddPostal")
            End If
            dsStaff.Clear()
            dsStaff.Dispose()
        End If

        Dim recvVoucherNumber As String = ""
        If cls02bank.m02Bank_WithCalPeriod("PAYV", "") = True Then
            recvVoucherNumber = cls00DocControl.DocControl_Add(cls02bank.Bank_Prefix("PAYV", pBankID), vppDocWidthPayv, calendarPeriod)
        Else
            recvVoucherNumber = cls00DocControl.DocControl_Add2(cls02bank.Bank_Prefix("PAYV", pBankID), vppDocWidthPayv)
        End If
        recvVoucherNumber = cls00Regional.String_Filter(recvVoucherNumber)
        Dim dsLength As New DataSet
        dsLength = pGetTableFields("m02payv", vpConnStr)
        pComments = Strings.Left(cls00Regional.String_Filter(pComments), pGetFieldLength(dsLength, "Comments"))
        cls00Connection.UpdateData("update m02payv " &
                                   " set Comments=N'" & pComments & "', " &
                                   " PostStatus='O',GLStatus='O',BankStatus='O', " &
                                   " VoucherNumber='" & recvVoucherNumber & "',  " &
                                   " CalendarPeriod='" & calendarPeriod & "', " &
                                   " GlPeriod='" & glPeriod & "', " &
                                   " ChequeCurrency='" & cls00Regional.String_Filter(pChequeCurrency) & "', " &
                                   " ExchangeRate=1,BankExchangeRate=1, " &
                                   " BaseAmount=" & pChequeAmt & ", " &
                                   " AppliedBase=" & pChequeAmt & ", " &
                                   " PaymentDate= " & cls00Regional.String_SQLDate(pReceiptDate) & " , " &
                                   " ChequeDate= " & cls00Regional.String_SQLDate(pReceiptDate) & " , " &
                                   " PaymentType='" & pPaymentType & "', " &
                                   " BankId='" & pBankID & "', " &
                                   " Cheque='" & pChequeRef & "', " &
                                   " ChequeAmount=" & pChequeAmt & ", " &
                                   " BankAmount=" & pChequeAmt & ", " &
                                   " ContactTypeAcc='" & contactType & "', " &
                                   " ContactType='" & contactType & "', " &
                                   " CustomerCodeAcc='" & custCode & "', " &
                                   " CustomerCode='" & custCode & "', " &
                                   " PaymentToAcc='" & custName & "', " &
                                   " PaymentTo='" & custName & "', " &
                                   " SourceRef = '" & pSourceRef & "', " &
                                   " Addr1 = '" & cls00Regional.String_Filter(Addr1) & "', " &
                                   " Addr2 = '" & cls00Regional.String_Filter(Addr2) & "', " &
                                   " Addr3 = '" & cls00Regional.String_Filter(Addr3) & "', " &
                                   " Addr4 = '" & cls00Regional.String_Filter(Addr4) & "', " &
                                   " EntryDate=getdate(), " &
                                   " Location='" & cls03Staff.Staff_getWHlocation(vpStaffId) & "', " &
                                   " Branch='" & cls03Staff.Staff_getBranch(vpStaffId) & "', " &
                                   " LoginStaffBranch='" & cls03Staff.Staff_getBranch(vpStaffId) & "' " &
                                   " where code=" & intSqlCode)

        Dim LsInvoiceNumber As String = ""

        For i = 0 To RowCount(ds02Sales) - 1
            Dim desc As String = Strings.Left(cls00Regional.String_Filter(pChequeRef), 500)
            Dim ItemSubCode As String = ""

            Dim ds02SalesDet As DataSet = cls00Connection.getDataSet("SELECT * FROM m02payabledet WHERE VoucherNumber='" & cls00Regional.String_Filter(GetDsValue(ds02Sales, "VoucherNumber", i)) & "' And SubCode='AGFC'")
            If RowCount(ds02SalesDet) > 0 Then
                ItemSubCode = "AGFC"
            End If
            ds02SalesDet.Clear()
            ds02SalesDet.Dispose()

            intSqlCode = cls02Payv.InitSqlCode("m02payvdet", "RefType", "StaffId", vpStaffId, vpConnStr)
            If intSqlCode = 0 Then Exit Sub
            Dim BalanceBase As Decimal = Val(pMpInvAmount(Val(GetDsValue(ds02Sales, "Code", i))))
            Dim seq As String = m02Payv_GetNextSequence(recvVoucherNumber)

            Dim costcode As String = GetDsValue(ds02Sales, "ReferenceYour", i)
            Dim custname2 As String = GetDsValue(ds02Sales, "CustName", i)
            Dim Contacttype2 As String = GetDsValue(ds02Sales, "ContactType", i)
            Dim CustCode2 As String = GetDsValue(ds02Sales, "CustCode", i)
            Dim Vendinv As String = GetDsValue(ds02Sales, "ReferenceYour", i)
            Dim Ledgername As String = cls02GL.COA_LedgerName(GetDsValue(ds02Sales, "LedgerCode", i), GetDsValue(ds02Sales, "SubLedgerCode", i))
            cls00Connection.UpdateData("UPDATE m02PayvDet SET LedgerName = '" & Ledgername & "', CustName = '" & custname2.Replace("'", "''") & "',ContactType = '" & Contacttype2 & "',CustCode = '" & CustCode2 & "',Vendinv = '" & cls00Regional.String_Filter(Vendinv) & "',EntryDate = GETDATE(), LastAddEdit  = GETDATE(), LastAddEditStaff  = '" & vpStaffId & "', costcode = '" & cls00Regional.String_Filter(costcode) & "', Sequence = '" & seq & "', VoucherNumber='" & recvVoucherNumber & "', SubCode='APIN',GST='" & IIf(vppTaxCountry.ToUpper = "MALAYSIA", "MY_NA", "NA") & "',GstRate=0,Quantity=1,ExchangeRate=1,ExchangePL=0,GstOriginal=0,Gstbase=0,Description ='" & desc & "',RefType='" & Strings.Left(cls00Regional.String_Filter(GetDsValue(ds02Sales, "VoucherNumber", i)), 25) & "' ,TaxBase=" & BalanceBase & ",UnitOriginal=" & BalanceBase & ",UnitBase=" & BalanceBase & ",ValueOriginal=" & BalanceBase & ",ValueBase=" & BalanceBase & ",AppliedOriginal=" & BalanceBase & ",AppliedBase=" & BalanceBase & ", Currency='" & cls00Regional.String_Filter(GetDsValue(ds02Sales, "Currency", i)) & "',LedgerCode='" & Strings.Left(cls00Regional.String_Filter(GetDsValue(ds02Sales, "LedgerCode", i)), 10) & "',ItemSubCode = '" & Strings.Left(cls00Regional.String_Filter(ItemSubCode), 25) & "' where code=" & intSqlCode)

            LsInvoiceNumber = LsInvoiceNumber & GetDsValue(ds02Sales, "VoucherNumber", i) & ","
        Next

        If LsInvoiceNumber.Length > 0 Then LsInvoiceNumber = Strings.Left(LsInvoiceNumber, LsInvoiceNumber.Length - 1)

        Call cls00Common.pProcessNullFields("m02payv", vpConnStr, "VoucherNumber='" & recvVoucherNumber & "'")
        Call DBSetNull2Zero("m02payv", "VoucherNumber", recvVoucherNumber)
        Call cls00Common.pProcessNullFields("m02payvDet", vpConnStr, "VoucherNumber='" & recvVoucherNumber & "'")
        Call DBSetNull2Zero("m02PayvDet", "VoucherNumber", recvVoucherNumber)
        Call cls02GL.UpdateHeader(recvVoucherNumber, "PAYV")
        If cls00Regional.Period_RVLOCK(calendarPeriod) = "Y" Then
            MsgBox(calendarPeriod & " is lock")
            Exit Sub
        End If
        Call Global.z02Payv.M02PAYV_UPDATE(recvCode, False)
        If pPrintReceipt Then
            If MsgBox("Do you want to [PRINT] Payment Voucher " & recvVoucherNumber & " ?", MsgBoxStyle.YesNo + MsgBoxStyle.DefaultButton2) = MsgBoxResult.Yes Then
                Call cls02Payv.Print_Payv(recvVoucherNumber)
            End If
        End If
    End Sub
    Public Sub pPayable_Detail_Insert(ByVal vVoucherNumber As String, ByVal vSubCode As String, ByVal vMainRefCode As String, ByVal vRefType As String, ByVal vCostCode As String,
                        ByVal vItemCode As String, ByVal vSequence As String, ByVal vDescription As String, ByVal vCurrency As String,
                        ByVal vQuantity As Double, ByVal vUnitMs As String, ByVal vExchangeRate As Double, ByVal vUnitOriginal As Double,
                        ByVal vUnitBase As Double, ByVal vValueOriginal As Double, ByVal vValueBase As Double, ByVal vAppliedOriginal As Double,
                        ByVal vAppliedBase As Double, ByVal vGstRate As Double, ByVal vGSTBase As Double, ByVal vGSTOriginal As Double,
                        ByVal vLedgerCode As String, ByVal vSubLedgerCode As String, ByVal vLedgername As String, ByVal vComments As String,
                        ByVal vGst As String, ByVal vGroupID As String, ByVal vGroupName As String, ByVal pContactType As String,
                        ByVal pCustCode As String, ByVal pCustName As String, Optional ByVal pRefSqlCode As Decimal = 0, Optional ByVal pSourceRef As String = "", Optional ByVal pDueDays As Double = 0,
                        Optional ByVal pSalesDate As String = "")
        Try
            Dim strSql As String = ""
            vSequence = Global.Z02Payable.m02Payable.m02Payable_GetNextSequence(vVoucherNumber)
            strSql = "INSERT INTO m02PayableDet(" _
                & "VoucherNumber, SubCode, MainRefCode, RefType, CostCode, ItemCode, Sequence, " _
                & "Description, Currency, Quantity, UnitMs, ExchangeRate, UnitOriginal, UnitBase, " _
                & "ValueOriginal, ValueBase, AppliedOriginal, AppliedBase, GstRate, GSTBase, GSTOriginal, LedgerCode, SubLedgerCode, " _
                & "Ledgername, Comments, Gst, GroupId, GrpDetName, DetailID, TaxBase, " _
                & "ContactType, CustCode, CustName, " _
                & "StaffId, EntryDate, LastAddEditStaff, LastAddEdit) "
            strSql = strSql & "VALUES(" _
                & "@VoucherNumber, @SubCode, @MainRefCode, @RefType, @CostCode, @ItemCode, @Sequence, " _
                & "@Description, @Currency, @Quantity, @UnitMs, @ExchangeRate, @UnitOriginal, @UnitBase, " _
                & "@ValueOriginal, @ValueBase, @AppliedOriginal, @AppliedBase, @GstRate, @GSTBase, @GSTOriginal, @LedgerCode, @SubLedgerCode, " _
                & "@Ledgername, @Comments, @Gst, @GroupId, @GrpDetName, @DetailID, @TaxBase, " _
                & "@ContactType, @CustCode, @CustName, " _
                & "@EntryStaff, GetDate(), @LastAddEditStaff, GetDate()) "

            ' Establish Connection
            Dim conn As New SqlConnection(vpConnStr)
            conn.Open()

            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            ' Add Command Parameters 
            cmdSql.Parameters.Add(New SqlParameter("@VoucherNumber", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@SubCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@MainRefCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@RefType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@CostCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ItemCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@Sequence", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@Description", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@Currency", SqlDbType.NVarChar))

            cmdSql.Parameters.Add(New SqlParameter("@Quantity", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@UnitMs", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ExchangeRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@UnitOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@UnitBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@ValueOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@ValueBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@AppliedOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@AppliedBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@GstRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@GSTBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@GSTOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@LedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@SubLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@Ledgername", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@Comments", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@Gst", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@GroupId", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@GrpDetName", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@DetailID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@TaxBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@ContactType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@CustCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@CustName", SqlDbType.NVarChar))

            cmdSql.Parameters.Add(New SqlParameter("@EntryStaff", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@LastAddEditStaff", SqlDbType.NVarChar))

            ' Set Parameter Values
            cmdSql.Parameters("@VoucherNumber").Value = vVoucherNumber
            cmdSql.Parameters("@SubCode").Value = vSubCode
            cmdSql.Parameters("@MainRefCode").Value = vMainRefCode
            cmdSql.Parameters("@RefType").Value = vRefType
            cmdSql.Parameters("@CostCode").Value = vCostCode
            cmdSql.Parameters("@ItemCode").Value = vItemCode
            cmdSql.Parameters("@Sequence").Value = vSequence
            cmdSql.Parameters("@Description").Value = vDescription
            cmdSql.Parameters("@Currency").Value = vCurrency
            cmdSql.Parameters("@Quantity").Value = Val(vQuantity)
            cmdSql.Parameters("@UnitMs").Value = vUnitMs
            cmdSql.Parameters("@ExchangeRate").Value = Val(vExchangeRate)
            cmdSql.Parameters("@UnitOriginal").Value = Val(vUnitOriginal)
            cmdSql.Parameters("@UnitBase").Value = Val(vUnitBase)
            cmdSql.Parameters("@ValueOriginal").Value = Val(vValueOriginal)
            cmdSql.Parameters("@ValueBase").Value = Val(vValueBase)
            cmdSql.Parameters("@AppliedOriginal").Value = Val(vAppliedOriginal)
            cmdSql.Parameters("@AppliedBase").Value = Val(vAppliedBase)
            cmdSql.Parameters("@GstRate").Value = Val(vGstRate)
            cmdSql.Parameters("@GSTBase").Value = Val(vGSTBase)
            cmdSql.Parameters("@GSTOriginal").Value = vGSTOriginal
            cmdSql.Parameters("@LedgerCode").Value = vLedgerCode
            cmdSql.Parameters("@SubLedgerCode").Value = vSubLedgerCode
            cmdSql.Parameters("@Ledgername").Value = vLedgername
            cmdSql.Parameters("@Comments").Value = vComments
            cmdSql.Parameters("@Gst").Value = vGst
            cmdSql.Parameters("@GroupId").Value = vGroupID
            cmdSql.Parameters("@GrpDetName").Value = vGroupName
            cmdSql.Parameters("@DetailID").Value = ""
            cmdSql.Parameters("@TaxBase").Value = vValueBase
            cmdSql.Parameters("@ContactType").Value = pContactType
            cmdSql.Parameters("@CustCode").Value = pCustCode
            cmdSql.Parameters("@CustName").Value = pCustName

            cmdSql.Parameters("@EntryStaff").Value = UCase(vpStaffId)
            cmdSql.Parameters("@LastAddEditStaff").Value = UCase(vpStaffId)

            ' Execute Query
            cmdSql.ExecuteNonQuery()
            cls00Common.pProcessNullFields("m02PayableDet", vpConnStr, "VoucherNumber='" & vVoucherNumber & "'")
            ' Close Connection 
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        Catch ex As Exception
            MsgBox("<m05HPApplMast.pHPAppl_Payable_Detail_Insert> " & ex.Message)
        End Try
    End Sub

    Public Sub GetRelatedPAYV_JRNV(ByVal voucherNumber As String, ByVal newLedgerCode As String, ByVal newSubLedgerCode As String,
                                   ByRef lsPayv As List(Of String), ByRef lsJrnv As List(Of String),
                                   ByRef lsPayvGL As List(Of String), ByRef lsJrnvGL As List(Of String))

        lsPayv.Clear()
        lsJrnv.Clear()

        lsPayvGL.Clear()
        lsJrnvGL.Clear()

        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT A.GlStatus, B.LedgerCode, B.SubLedgerCode, A.VoucherNumber FROM m02Payv A INNER JOIN m02PayvDet B ON A.VoucherNumber=B.VoucherNumber WHERE B.RefType='" & cls00Regional.String_Filter(voucherNumber) & "' And B.SubCode='APIN'")
            For Each r As DataRow In dsTmp.Tables(0).Rows
                If Not newLedgerCode.Equals(r("LedgerCode")) OrElse Not newSubLedgerCode.Equals(cls00Regional.Nothing_toString(r("SubLedgerCode"))) Then
                    lsPayv.Add(r("VoucherNumber"))
                    If r("GlStatus").Equals("G") Then
                        lsPayvGL.Add(r("VoucherNumber"))
                    End If
                End If
            Next
        End Using

        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT A.GlStatus, B.LedgerCode, B.SubLedgerCode, A.VoucherNumber FROM m02Jrnv A INNER JOIN m02JrnvDet B ON A.VoucherNumber=B.VoucherNumber WHERE B.RefType='" & cls00Regional.String_Filter(voucherNumber) & "' And B.Sub='APIN'")
            For Each r As DataRow In dsTmp.Tables(0).Rows
                If Not newLedgerCode.Equals(r("LedgerCode")) OrElse Not newSubLedgerCode.Equals(cls00Regional.Nothing_toString(r("SubLedgerCode"))) Then
                    lsJrnv.Add(r("VoucherNumber"))
                    If r("GlStatus").Equals("G") Then
                        lsJrnvGL.Add(r("VoucherNumber"))
                    End If
                End If
            Next
        End Using
    End Sub

    Public Function IsReversable(ByVal code As Decimal, ByVal isPrompt As Boolean) As Boolean
        IsReversable = False

        Dim voucherNumber As String = ""
        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT PostStatus, GlStatus, VoucherNumber, CalendarPeriod FROM m02Payable WHERE Code=" & code)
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

                If cls00Regional.Period_ARLockA(GetDsValue(dsTmp, "CalendarPeriod")) = "Y" Then
                    If isPrompt Then MsgBox("This Calendar Period is LOCKED for AMEND!")
                    Exit Function
                End If

            End If
        End Using

        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT A.VoucherNumber FROM m02Payv A INNER JOIN m02PayvDet B ON A.VoucherNumber=B.VoucherNumber 
                                                             WHERE B.SubCode='APIN' And B.RefType='" & cls00Regional.String_Filter(voucherNumber) & "' And A.PostStatus='P'")
            If RowCount(dsTmp) > 0 Then
                If isPrompt Then MsgBox("Already has Payment: " & GetDsValue(dsTmp, "VoucherNumber"))
                Exit Function
            End If
        End Using

        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT A.VoucherNumber FROM m02Jrnv A INNER JOIN m02JrnvDet B ON A.VoucherNumber=B.VoucherNumber 
                                                             WHERE B.Sub='APIN' And B.RefType='" & cls00Regional.String_Filter(voucherNumber) & "' And A.PostStatus='P'")
            If RowCount(dsTmp) > 0 Then
                If isPrompt Then MsgBox("Already has Journal: " & GetDsValue(dsTmp, "VoucherNumber"))
                Exit Function
            End If
        End Using

        IsReversable = True
    End Function

    Public Function IsUpdatable(ByVal salesDate As Date, ByVal isPrompt As Boolean) As Boolean
        IsUpdatable = False

        If cls00Regional.Period_APLOCK(cls00Regional.Period_Calendar(salesDate)) = "Y" Then
            If isPrompt Then MsgBox("This Calendar Period is LOCKED for AMEND!")
            Exit Function
        End If

        IsUpdatable = True
    End Function

End Class
