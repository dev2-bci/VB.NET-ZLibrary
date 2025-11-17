Option Explicit On

#Region "LIBRARIES"
' Standard Libraries
Imports System.Data.SqlClient

' Customize Libraries
Imports ZLibrary
Imports ZLibrary.mGlobal
Imports ZSelection
Imports System.Drawing
Imports System.Windows.Forms
#End Region

Public Class z02Sales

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
            Throw ex
        End Try
    End Function

    Public Function m02Sales_Update_CheckError(ByVal pVoucherNumber As String) As Boolean
        m02Sales_Update_CheckError = False
        Dim ds02SalesDet As DataSet, strSql As String

        strSql = "UPDATE m02SalesDet SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', EC = '' WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' "
        If cls00Connection.UpdateData(strSql, vpConnStr) = False Then
            Throw New Exception("m02Sales_Update_CheckError wrong")
        End If

        Try
            strSql = "SELECT * FROM m02SalesDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' "
            ds02SalesDet = cls00Connection.getDataSet(strSql, vpConnStr)

            If ds02SalesDet.Tables(0).Rows.Count > 0 Then
                Dim I As Integer
                For I = 0 To ds02SalesDet.Tables(0).Rows.Count - 1
                    If ds02SalesDet.Tables(0).Rows(I)!SubCode.ToString = "STCK" Then
                        If cls14Stock.StockID_Exist(ds02SalesDet.Tables(0).Rows(I)!RefType.ToString) = False Then
                            m02Sales_Update_CheckError = True
                            If cls00Connection.UpdateData(" UPDATE m02SalesDet SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', EC = 'MS' WHERE Code = " & ds02SalesDet.Tables(0).Rows(I)!Code.ToString, vpConnStr) = False Then
                                Throw New Exception("m02Sales_Update_CheckError wrong")
                            End If
                        End If
                    End If
                Next
            End If

            ds02SalesDet.Clear()
            ds02SalesDet.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function m02Sales_WarehouseLocation_CheckError(ByVal pVoucherNumber As String) As Boolean
        Try
            m02Sales_WarehouseLocation_CheckError = False

            If vppAutoDeductStock Then Exit Function

            Dim ds02SalesDet As DataSet, strSql As String

            strSql = "UPDATE m02SalesDet SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', EC = '' WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' "
            If cls00Connection.UpdateData(strSql, vpConnStr) = False Then
                Throw New Exception("m02Sales_WarehouseLocation_CheckError wrong")
            End If

            strSql = "SELECT * FROM m02SalesDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' "
            ds02SalesDet = cls00Connection.getDataSet(strSql, vpConnStr)

            If ds02SalesDet.Tables(0).Rows.Count > 0 Then
                Dim I As Integer
                For I = 0 To ds02SalesDet.Tables(0).Rows.Count - 1
                    If ds02SalesDet.Tables(0).Rows(I)!SubCode.ToString = "STCK" Then
                        If ds02SalesDet.Tables(0).Rows(I)!CostCode.ToString.Trim = "" AndAlso
                           ds02SalesDet.Tables(0).Rows(I)!ItemCode.ToString.Trim = "" Then
                            m02Sales_WarehouseLocation_CheckError = True
                            If cls00Connection.UpdateData(" UPDATE m02SalesDet SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', EC = 'IW' WHERE Code = " & ds02SalesDet.Tables(0).Rows(I)!Code.ToString, vpConnStr) = False Then
                                Throw New Exception("m02Sales_WarehouseLocation_CheckError wrong")
                            End If
                        End If
                    End If
                Next
            End If

            ds02SalesDet.Clear()
            ds02SalesDet.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Sub Update_ARIN(ByVal pDsHeader As DataSet, ByVal pDsDetail As DataSet, ByVal pAction As String, ByVal I As Integer)
        Update_ARIN(pDsHeader, pDsDetail, pAction, I, False, False)
    End Sub

    Public Sub Update_ARIN(ByVal pDsHeader As DataSet, ByVal pDsDetail As DataSet, ByVal pAction As String, ByVal I As Integer, pNoLoopSO As Boolean, pLastRecord As Boolean)
        Try
            With pDsDetail
                Select Case .Tables(0).Rows(I)!SubCode.ToString
                    Case "LWCS", "STCS" : Call cls08Law.CaseDisb_LWCS(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "CostCode", I), Val(GetDsValue(pDsDetail, "Quantity", I)), GetDsValue(pDsDetail, "ValueBase", I), "ARIN", pAction)
                    Case "LWPF", "STPF" : Call cls08Law.Case_LWPF(GetDsValue(pDsDetail, "RefType", I), Val(GetDsValue(pDsDetail, "ValueBase", I)), pAction)
                    Case "VEIS" '
                        If Trim(GetDsValue(pDsDetail, "RefType", I)).StartsWith("ZWSA:") = False Then
                            Call cls05ZWheels.VHP01_HPVIDT01_UPDATE(GetDsValue(pDsDetail, "RefType", I), "S", GetDsValue(pDsDetail, "VoucherNumber", I), GetDsValue(pDsHeader, "Salesdate"), Val(GetDsValue(pDsDetail, "ValueBase", I)), Val(GetDsValue(pDsDetail, "GSTBase", I)), GetDsValue(pDsDetail, "Description", I), "ZA", GetDsValue(pDsDetail, "SubCode", I), GetDsValue(pDsDetail, "ItemCode", I), pAction, "ARIN", IIf(IsDate(GetDsValue(pDsHeader, "EntryDate")), GetDsValue(pDsHeader, "Salesdate"), GetDsValue(pDsHeader, "EntryDate")),, GetDsValue(pDsHeader, "CustCode"), GetDsValue(pDsHeader, "CustName"), oAmount:=Val(GetDsValue(pDsDetail, "ValueOriginal", I)), oGSTAmt:=Val(GetDsValue(pDsDetail, "GSTOriginal", I)))
                        End If
                    Case "VESL"
                        Dim RefType = GetDsValue(pDsDetail, "RefType", I)
                        Dim subCode = GetDsValue(pDsDetail, "subcode", I)
                        Dim salesDate = GetDsValue(pDsHeader, "Salesdate")
                        Dim AppliedBase = Val(GetDsValue(pDsDetail, "AppliedBase", I))
                        Dim date1 = IIf(IsDate(GetDsValue(pDsHeader, "EntryDate")), GetDsValue(pDsHeader, "Salesdate"), GetDsValue(pDsHeader, "EntryDate"))
                        Call cls05ZWheels.VHP01_HPVPTS01_UPDATE(RefType, subCode, "R", GetDsValue(pDsDetail, "VoucherNumber", I), salesDate, AppliedBase, GetDsValue(pDsHeader, "ReferenceYour"), salesDate, GetDsValue(pDsDetail, "Description", I), "ZA", pAction, "ARIN", date1, Val(GetDsValue(pDsDetail, "AppliedOriginal", I)), GetDsValue(pDsDetail, "currency", I), GetDsValue(pDsDetail, "ItemCode", I), "")
                        Call cls05VT.pRecalculateStockMaster_4SalesAgreement(GetDsValue(pDsDetail, "RefType", I))
                    Case "VEST"
                        Call cls05ZWheels.VHP01_HPVCOS01_UPDATE(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsHeader, "CustCode"), GetDsValue(pDsHeader, "CustName"), GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "Salesdate"), GetDsValue(pDsDetail, "Description", I), "", GetDsValue(pDsDetail, "Comments", I), Val(GetDsValue(pDsDetail, "ValueBase", I)), GetDsValue(pDsDetail, "Gst", I), Val(GetDsValue(pDsDetail, "GSTBase", I)), GetDsValue(pDsHeader, "ReferenceOur"), IIf(GetDsValue(pDsHeader, "EntryDate") = "", GetDsValue(pDsHeader, "SalesDate"), GetDsValue(pDsHeader, "EntryDate")), "ZA", "ARIN", pAction, GetDsValue(pDsDetail, "Code", I))
                    Case "VEPU" : Call cls05ZWheels.VHP01_HPVPTS01_UPDATE(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "subcode", I), "P", GetDsValue(pDsDetail, "VoucherNumber", I), GetDsValue(pDsHeader, "Salesdate"), -Val(GetDsValue(pDsDetail, "AppliedBase", I)), GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "Salesdate"), GetDsValue(pDsDetail, "Description", I), "ZA", pAction, "ARIN", IIf(IsDate(GetDsValue(pDsHeader, "EntryDate")), GetDsValue(pDsHeader, "Salesdate"), GetDsValue(pDsHeader, "EntryDate")), -Val(GetDsValue(pDsDetail, "AppliedOriginal", I)), GetDsValue(pDsDetail, "currency", I), GetDsValue(pDsDetail, "ItemCode", I), "")
                        Call cls05VT.pRecalculateStockMaster(GetDsValue(pDsDetail, "RefType", I))
                    Case "VECM"
                        If GSPostBrokerCommFromSP = True And GetDsValue(pDsDetail, "ItemCode", I).ToUpper = "BRCOMM" And GetDsValue(pDsDetail, "RefType", I).Trim <> "" And GetDsValue(pDsDetail, "subtype", I).Trim <> "" Then
                            cls05VT.pUpdateVSBroker(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "SubType", I), Val(GetDsValue(pDsDetail, "ValueBase", I)), False)
                        End If
                        If GetDsValue(pDsDetail, "ItemCode", I).Trim = "FINCOMM" Or GetDsValue(pDsDetail, "ItemCode", I).Trim = "FININCT" Or GetDsValue(pDsDetail, "ItemCode", I).Trim = "INSCOMM" Then
                            Dim Type As String = ""
                            If GetDsValue(pDsDetail, "ItemCode", I) = "FINCOMM" Then
                                Type = "FC"
                            ElseIf GetDsValue(pDsDetail, "ItemCode", I) = "FININCT" Then
                                Type = "FI"
                            ElseIf GetDsValue(pDsDetail, "ItemCode", I) = "INSCOMM" Then
                                Type = "IC"
                            End If
                            Call cls05ZWheels.VHP01_HPVCMM01_UPDATE(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "subcode", I), GetDsValue(pDsDetail, "SubType", I), Type, Val(GetDsValue(pDsDetail, "ValueBase", I)), Val(GetDsValue(pDsDetail, "ValueBase", I)), CDate(GetDsValue(pDsHeader, "Salesdate")), "", "ZA", "ARIN", GetDsValue(pDsHeader, "VoucherNumber"), pAction, GetDsValue(pDsDetail, "ITEMSUBCODE", I), GetDsValue(pDsDetail, "Description", I), , Val(GetDsValue(pDsDetail, "Code", I)))
                            Call cls05ZWheels.VHP01_HPVECM_COMMISSION(GetDsValue(pDsDetail, "RefType", I), "")
                        Else
                            Call cls05ZWheels.VHP01_HPVCMM01_UPDATE(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "subcode", I), GetDsValue(pDsDetail, "SubType", I), Strings.Left(GetDsValue(pDsDetail, "ItemCode", I), 1), Val(GetDsValue(pDsDetail, "ValueBase", I)), Val(GetDsValue(pDsDetail, "ValueBase", I)), CDate(GetDsValue(pDsHeader, "Salesdate")), "", "ZA", "ARIN", GetDsValue(pDsHeader, "VoucherNumber"), pAction, GetDsValue(pDsDetail, "ITEMSUBCODE", I), GetDsValue(pDsDetail, "Description", I), , Val(GetDsValue(pDsDetail, "Code", I)))
                        End If
                    Case "MIIN" : Call cls05MI.VHP01_HPDORP01_UPDATE("", GetDsValue(pDsHeader, "Salesdate"), GetDsValue(pDsHeader, "CalendarPeriod"), Val(GetDsValue(pDsDetail, "AppliedBase", I)), "MIIN", GetDsValue(pDsDetail, "CostCode", I), GetDsValue(pDsHeader, "CustName"), GetDsValue(pDsDetail, "ItemCode", I), vpStaffId, "ZA", "ARIN", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsDetail, "RefType", I), "", "S", pAction)
                    Case "SERV"
                        UpdateSeviceRecordDet(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "VoucherNumber", I), pAction, GetDsValue(pDsHeader, "DocType").ToUpper())
                        UpdateServiceContract(GetDsValue(pDsDetail, "CostCode", I), pAction)
                    Case "EATS"
                        If vppDeductStockBy.ToUpper = "SALESINVOICE" Then
                            Call cls14Stock.m14Stock_ARIN(pDsHeader, pDsDetail, I, pAction)
                        End If

                    Case "STCK"

                        If pAction = "U" Then
                            Call pAddSalesDetWHLoca(pDsDetail, I)
                            If Not GetDsValue(pDsDetail, "AssembleID", I).Trim.Equals(String.Empty) Then
                                Call cls14Stock.m14Stock_AddKitTransaction(GetDsValue(pDsDetail, "AssembleID", I), GetDsValue(pDsDetail, "VoucherNumber", I), "SALES", GetDsValue(pDsHeader, "Salesdate"), GetDsValue(pDsDetail, "Quantity", I))
                            End If
                        End If

                        Dim avgCost As Decimal = cls14Stock.m14Stock_AvgCostForSales(GetDsValue(pDsDetail, "Reftype", I), GetDsValue(pDsHeader, "SalesDate"))

                        If (pAction = "R" And GetDsValue(pDsDetail, "URCST", I) = "R") Or (pAction = "U" And GetDsValue(pDsDetail, "URCST", I) = "U") Then
                            Call cls14Stock.m14Stock_ARIN(pDsHeader, pDsDetail, I, pAction)
                        End If

                        Call cls14Stock.m14Stock_UpdateLastSellingPrice("STCK", GetDsValue(pDsDetail, "Reftype", I), GetDsValue(pDsHeader, "ContactType"), GetDsValue(pDsHeader, "CustCode"), GetDsValue(pDsHeader, "CustName"), GetDsValue(pDsHeader, "VoucherNumber"), pAction)
                        Call cls14Stock.m14Stock_UpdateStockCostTrans("ARIN", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "SalesDate"), GetDsValue(pDsDetail, "Reftype", I), avgCost, pAction)

                        If pAction = "R" Then
                            Call pDeleteSalesDetWHLoca(GetDsValue(pDsDetail, "Code", I))
                            If GetDsValue(pDsDetail, "AssembleID", I).Trim <> "" Then
                                cls00Connection.UpdateData("delete from m14KitTransaction where RefNo=N'" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "VoucherNumber")) & "' and WkOrder=N'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "AssembleID", I)) & "'")
                            End If
                        End If
                    Case "STID"
                        If vppUpdateSellingPriceIncludeSTID Then
                            Call cls14Stock.m14Stock_UpdateLastSellingPrice("STID", GetDsValue(pDsDetail, "Reftype", I), GetDsValue(pDsHeader, "ContactType"), GetDsValue(pDsHeader, "CustCode"), GetDsValue(pDsHeader, "CustName"), GetDsValue(pDsHeader, "VoucherNumber"), pAction)
                        End If

                        If pAction = "U" Then
                            Call cls14Stock.m14Stock_AddIndentTransaction(GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "SalesDate"), GetDsValue(pDsHeader, "ContactType"), GetDsValue(pDsHeader, "CustCode"),
                                              GetDsValue(pDsHeader, "CustName"), GetDsValue(pDsDetail, "Reftype", I), Val(GetDsValue(pDsDetail, "UnitOriginal", I)), Val(GetDsValue(pDsDetail, "Quantity", I)),
                                              Val(GetDsValue(pDsDetail, "ValueOriginal", I)), GetDsValue(pDsDetail, "Currency", I), Val(GetDsValue(pDsDetail, "SoCode", I)))
                        Else
                            Call cls14Stock.m14Stock_DeleteIndentTransaction(GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsDetail, "Reftype", I))
                        End If

                    Case "PROJ"
                        If DBNull2False(GetDsValue(pDsHeader, "AutoPost")) = True Then
                            If pAction = "U" Then
                                'Pass in values for SrcModule & SrcSqlCode fields
                                'Add data into m12ProjectTransaction
                                Call cls12Project.ProjectTrans_Add(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsDetail, "CostCode", I),
                                   GetDsValue(pDsHeader, "GlPeriod"), GetDsValue(pDsHeader, "CalendarPeriod"), "ARIN",
                                    GetDsValue(pDsHeader, "SalesDate"), GetDsValue(pDsDetail, "VoucherNumber", I), GetDsValue(pDsDetail, "SubType", I) & "",
                                    GetDsValue(pDsHeader, "ContactType"), GetDsValue(pDsHeader, "CustCode"), GetDsValue(pDsDetail, "Description", I),
                                     GetDsValue(pDsDetail, "UnitMs", I), Val(GetDsValue(pDsDetail, "Quantity", I)), -Val(GetDsValue(pDsDetail, "ValueOriginal", I)), , ,
                                    "ARIN", GetDsValue(pDsDetail, "code", I), Val(GetDsValue(pDsDetail, "exchangeRate")))
                            Else 'When pAction = "R"
                                'Delete data from m12ProjectTransaction
                                Call cls12Project.ProjectTrans_Delete(GetDsValue(pDsDetail, "VoucherNumber", I))
                            End If
                        End If
                    Case "RICS"
                        Call cls21Hire.m21CostType_ARIN(pDsHeader, pDsDetail, pAction, I, "ZACC", "ARIN")
                    Case "RISV"
                        Call cls21Hire.m21ScrappedValueRentalItem_ARIN(pDsHeader, pDsDetail, pAction, I)
                        Call cls21Hire.m21ScrappedValueAssetAccountInfo_ARIN(pDsHeader, pDsDetail, pAction, I)
                        Call cls21Hire.SalesUpdateRentalItems_RISV(pDsDetail, pAction, I)
                    Case "HIRE"
                        'cls00Connection.UpdateData("UPDATE m02sales SET MAINDETREF =(SELECT ITEMSNO FROM M21RENTALITEMS WHERE RENTITEMID=(SELECT TOP 1 REFTYPE FROM m02salesDET WHERE VOUCHERNUMBER='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "VOUCHERNUMBER")) & "' AND SUBCODE='HIRE' ORDER BY CODE )) WHERE VOUCHERNUMBER='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "VOUCHERNUMBER", I)) & "'")
                        If pAction = "R" Then
                            cls00Connection.UpdateData("Update m02sales set WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', MainDetRef ='' where vouchernumber ='" & GetDsValue(pDsDetail, "VoucherNumber", I) & "' ")
                            If vpMod2142 And vpMod2143 Then
                                cls21Hire.pReverseAssetsDet(GetDsValue(pDsHeader, "VoucherNumber"))
                            End If
                        ElseIf pAction = "U" Then
                            Dim dsrental As New DataSet
                            dsrental = cls00Connection.getDataSet("Select itemsno from m21Rentalitems where RentItemID = '" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "' ")
                            If RowCount(dsrental) > 0 Then
                                Dim vitemSNO As String = ""

                                Dim dssales As New DataSet
                                dssales = cls00Connection.getDataSet("Select MainDetRef from m02sales where Vouchernumber = '" & GetDsValue(pDsHeader, "Vouchernumber") & "'")
                                If RowCount(dssales) > 0 Then
                                    If GetDsValue(dssales, "MainDetRef") = "" Then
                                        vitemSNO = GetDsValue(dsrental, "ItemsNo")
                                    Else
                                        vitemSNO = GetDsValue(dssales, "MainDetRef") & ";" & GetDsValue(dsrental, "ItemsNo")
                                    End If
                                    cls00Connection.UpdateData("Update m02sales set WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', MainDetRef ='" & Strings.Left(vitemSNO, 25) & "' where vouchernumber ='" & GetDsValue(pDsDetail, "VoucherNumber", I) & "' ")
                                End If
                                dssales.Clear()
                                dssales.Dispose()
                            End If
                            If vpMod2142 And vpMod2143 Then
                                cls21Hire.pUpdateAssetsDet(GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "ReferenceOur"), GetDsValue(pDsDetail, "MainRefCode", I), GetDsValue(pDsDetail, "RefType", I))
                            End If
                            dsrental.Clear()
                            dsrental.Dispose()
                        End If

                        If cls21Hire.isConsolidateInvoiceInvoiceBy = True Then
                            Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m02SalesDet WHERE VoucherNumber=N'" & GetDsValue(pDsHeader, "Vouchernumber") & "' AND RefType=N'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "' ")
                            If RowCount(dsTmp) > 0 Then
                                Call cls21Hire.m21Rental_SetLastInvoiceInfo(GetDsValue(dsTmp, "MainRefCode"))
                            End If
                            dsTmp.Clear()
                            dsTmp.Dispose()
                        Else
                            Call cls21Hire.m21Rental_SetLastInvoiceInfo(GetDsValue(pDsHeader, "ReferenceYour"))
                        End If
                    Case "FLIN", "FLOT"
                        Dim salesDate As Date = Date.MinValue
                        If IsDate(GetDsValue(pDsHeader, "OperationDate")) Then
                            salesDate = CDate(GetDsValue(pDsHeader, "OperationDate"))
                        Else
                            salesDate = CDate(GetDsValue(pDsHeader, "SalesDate"))
                        End If
                        Call cls05FT.VHP01_HPFLTS01_UPDATE(GetDsValue(pDsDetail, "RefType", I), "R", GetDsValue(pDsDetail, "VoucherNumber", I),
                                                           salesDate, GetDsValue(pDsHeader, "CalendarPeriod"),
                                                           Val(GetDsValue(pDsDetail, "ValueBase", I)), Val(GetDsValue(pDsDetail, "GSTBase", I)), "",
                                                           salesDate, Left(GetDsValue(pDsDetail, "Description", I), 500),
                                                           "ZA", pAction, "ARIN", IIf(IsDate(GetDsValue(pDsHeader, "EntryDate")) = False,
                                                           salesDate, GetDsValue(pDsHeader, "EntryDate")),
                                                           GetDsValue(pDsDetail, "SubCode", I), GetDsValue(pDsDetail, "ITEMCODE", I), GetDsValue(pDsDetail, "ITEMSUBCODE", I),
                                                           GetDsValue(pDsHeader, "CustCode"), GetDsValue(pDsHeader, "CustName"), "", GetDsValue(pDsDetail, "SourceRef", I))


                        Call cls05FT.HPFLOT01_UPDATE(pAction, pDsHeader, pDsDetail, I, "ARIN")
                        If GSINcludeFloorInCostToVest AndAlso cls05FT.pGetIncludeToVEST(GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsDetail, "SubCode", I), GetDsValue(pDsDetail, "ItemSubCode", I)) Then
                            If GetDsValue(pDsDetail, "ITEMSUBCODE", I) = "FLIN-OTHER-COST" Then
                                Call cls05FT.VHP01_HPVCOS81_UPDATE(pAction, pDsHeader, pDsDetail, I, "RECV")
                            End If
                        End If

                        If GetDsValue(pDsDetail, "SUBCODE", I) = "FLOT" Then Call cls05FT.pRecalculateFlOT_By_SubClass(GetDsValue(pDsDetail, "RefType", I))
                        If GetDsValue(pDsDetail, "SUBCODE", I) = "FLIN" Then Call cls05FT.pRecalculateFlIN_By_SubClass(GetDsValue(pDsDetail, "RefType", I))

                        'sAME AS RECV UPDATE
                        If GetDsValue(pDsDetail, "SUBCODE", I) = "FLIN" Then Call cls05FT.FLIN_EXT(GetDsValue(pDsDetail, "RefType", I))
                        '    If GetDsValue(pDsDetail, "SUBCODE", I) = "FLIN" Then Call cls05VT.UpdateFloorStockDate(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "FlrTransDateFrom", I), GetDsValue(pDsDetail, "FlrTransDateTo", I)) '[jiancheng] 20130403 ST201304-016
                        If GetDsValue(pDsDetail, "SUBCODE", I) = "FLIN" Then Call cls05FT.UpdateFloorStockInterest(GetDsValue(pDsDetail, "RefType", I)) '[jiancheng] 20130409 ST201304-061



                    Case "CONT"
                        Call cls03ContraMaster.ContraModule_Update(pDsHeader, pDsDetail, I, pAction, "ARIN")
                    Case "RMTF"
                        Select Case pAction
                            Case "U"
                                Call cls21Hire.AddMemberTransaction(Val(GetDsValue(pDsDetail, "code", I)), "AR", Val(GetDsValue(pDsDetail, "ValueBase", I)), GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "CostCode", I), GetDsValue(pDsDetail, "ItemCode", I), "", GetDsValue(pDsHeader, "VoucherNumber"), Val(GetDsValue(pDsDetail, "WeekDays", I)), Val(GetDsValue(pDsDetail, "WeekEnd", I)))
                            Case "R"
                                cls00Connection.UpdateData("delete from m21MemberTrans where DocType = 'AR' and RefSQLID=" & Val(GetDsValue(pDsDetail, "code", I)))
                        End Select
                    Case "PMTF"
                        Select Case pAction
                            Case "U"
                                Dim dsLength As New DataSet
                                dsLength = pGetTableFields("m18MemberActivity", vpConnStr)
                                Dim ClientID As String = cls00Regional.String_Filter(Strings.Left(GetDsValue(pDsDetail, "RefType", I), pGetFieldLength(dsLength, "ClientID")))
                                Dim ClientName As String = cls18POS.m18Member_Name(ClientID)
                                Dim sqlStr As String = "insert into m18MemberActivity(StaffID ,Staff,Type ,ClientID,ClientName ,dateActivity,TimeActivity ,Purpose ,Reference ,ModuleX, Points)"
                                sqlStr = sqlStr & "VALUES(N'" & cls00Regional.String_Filter(Strings.Left(vpStaffId, pGetFieldLength(dsLength, "StaffID"))) & "',N'" & cls00Regional.String_Filter(Strings.Left(vpStaffId, pGetFieldLength(dsLength, "Staff"))) & "','MEMBER',N'" & ClientID & "',N'" & ClientName & "',convert(datetime,'" & Now.ToString("dd/MM/yyyy HH:mm") & "',103),'" & Now.ToString("HH:mm:ss") & "','Member Point Offset " & Val(GetDsValue(pDsDetail, "Points", I)) & "',N'" & cls00Regional.String_Filter(Strings.Left(GetDsValue(pDsHeader, "VoucherNumber"), pGetFieldLength(dsLength, "Reference"))) & "','ARIN', " & Val(GetDsValue(pDsDetail, "Points", I)) & ")"
                                cls00Connection.UpdateData(sqlStr)
                            Case "R"
                                cls00Connection.UpdateData("delete from m18MemberActivity where Reference=N'" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "VoucherNumber")) & "' and ModuleX='ARIN'")
                        End Select
                    Case "PVOU"
                        Call m02Sales_UpdateVoucher(pAction, GetDsValue(pDsDetail, "code", I))
                    Case "DEPO"
                        Call cls02Deposit.m02DepositTrans_DEPO_Update(pAction, GetDsValue(pDsDetail, "RefType", I), "ARIN", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "SalesDate"), GetDsValue(pDsDetail, "Description", I), Val(GetDsValue(pDsDetail, "AppliedBase", I)), Val(GetDsValue(pDsDetail, "AppliedOriginal", I)), 0, 0, GetDsValue(pDsDetail, "Currency", I), Val(GetDsValue(pDsDetail, "Code", I)))
                    Case "DEPU"
                        Call cls02Deposit.m02Deposit_DEPU(pAction, GetDsValue(pDsHeader, "VoucherNumber"), Val(GetDsValue(pDsDetail, "Code", I)), "ARIN")
                        Call cls02Deposit.m02DepositTrans_DEPO_Update(pAction, GetDsValue(pDsDetail, "RefType", I), "ARIN", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "SalesDate"), GetDsValue(pDsDetail, "Description", I), Val(GetDsValue(pDsDetail, "AppliedBase", I)), Val(GetDsValue(pDsDetail, "AppliedOriginal", I)), 0, 0, GetDsValue(pDsDetail, "Currency", I), Val(GetDsValue(pDsDetail, "Code", I)))
                    Case "DEPS"
                        Call cls02Deposit.m02Deposit_DEPS(pAction, GetDsValue(pDsHeader, "VoucherNumber"), Val(GetDsValue(pDsDetail, "Code", I)), GetDsValue(pDsHeader, "Source"))
                    Case "AGFC"
                        Call cls05HAG.m05HAG_SalesAGFCUpdate(pAction, GetDsValue(pDsDetail, "VoucherNumber", I), Val(GetDsValue(pDsDetail, "RefSqlCode", I)))
                    Case "HPAG"
                        Dim CostCode = GetDsValue(pDsDetail, "CostCode", I)
                        If CostCode = "LOAN-RECEIVE" Then
                            Dim PaidAmt = Format2Value(GetDsValue(pDsDetail, "AppliedBase", I))
                            Dim PaidDate = Now.ToString("yyyy-MM-dd")
                            If IsDate(GetDsValue(pDsHeader, "SalesDate")) Then
                                PaidDate = CDate(GetDsValue(pDsHeader, "SalesDate")).ToString("yyyy-MM-dd")
                            End If
                            Dim Hp_Ac = GetDsValue(pDsDetail, "RefType", I)
                            cls00Connection.UpdateDataZW("update HPAGMAST01 set LoanRecvDate='" & PaidDate & "', LoanAmtRecv='" & PaidAmt & "' Where HP_AC='" & Hp_Ac & "'")
                        End If
                    Case "AGFN", "AGDL", "AGSL"
                        Call cls05HAG.VHP01_HPAGTran01_UPDATE(GetDsValue(pDsDetail, "RefType", I), "R", GetDsValue(pDsDetail, "VoucherNumber", I), CDate(GetDsValue(pDsHeader, "SalesDate")), Val(GetDsValue(pDsDetail, "ValueBase", I)),
                                                              Val(GetDsValue(pDsDetail, "GSTBase", I)), "ARIN", CDate(GetDsValue(pDsHeader, "SalesDate")),
                                                              Left(GetDsValue(pDsDetail, "Description", I), 500), "AR", pAction, GetDsValue(pDsDetail, "SUBCODE", I),
                                                              IIf(IsDate(GetDsValue(pDsHeader, "EntryDate")) = False, CDate(GetDsValue(pDsHeader, "SalesDate")),
                                                              GetDsValue(pDsHeader, "EntryDate")), GetDsValue(pDsDetail, "subcode", I) & "", GetDsValue(pDsDetail, "ItemCode", I) & "",
                                                              GetDsValue(pDsDetail, "ITEMSUBCODE", I) & "", GetDsValue(pDsHeader, "CustCode"), GetDsValue(pDsHeader, "CustName"))
                        cls05HAG.pRecalculateHPAG_By_SubClass(GetDsValue(pDsDetail, "RefType", I))

                        If Val(GetDsValue(pDsDetail, "RefSqlCode", I)) <> 0 Then
                            cls05HAG.HPAG_FINCODEALER_CommPaid(GetDsValue(pDsDetail, "RefSqlCode", I))

                        End If
                        If pAction = "U" Then

                        ElseIf pAction = "R" Then

                        End If
                    Case "HPCM"
                        Call cls05HP.VHP01_HPLNREL01_UPDATE(pAction, GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "SUBCODE", I), "RECV", GetDsValue(pDsDetail, "subtype", I), GetDsValue(pDsDetail, "VoucherNumber", I), CDate(GetDsValue(pDsHeader, "SalesDate")), Val(GetDsValue(pDsDetail, "ValueBase", I)),
                                                            GetDsValue(pDsDetail, "GST", I), Val(GetDsValue(pDsDetail, "GSTRATE", I)), Val(GetDsValue(pDsDetail, "GstBase", I)), Val(GetDsValue(pDsDetail, "AppliedBase", I)), GetDsValue(pDsDetail, "Description", I))
                    Case "TKSU", "TKSA", "TKSR"
                        If GetDsValue(pDsHeader, "Source") = "EATS-TKOrd" Then
                            Call cls33IEats.m33TkContract_UpdateInvoiceInfoTKOrd(pAction, GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "Rev_No", I), GetDsValue(pDsDetail, "VoucherNumber", I))
                        Else
                            Call cls33IEats.m33TkContract_UpdateInvoiceInfo(pAction, GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "Rev_No", I), GetDsValue(pDsDetail, "VoucherNumber", I))
                        End If
                    Case "STMC"
                        If pAction.ToUpper = "U" Then
                            If vpMainCompNo.Trim <> "" Then
                                Call pPostInvoiceToMainCompany(GetDsValue(pDsHeader, "MainCompInvoice"), GetDsValue(pDsDetail, "RefType", I), Val(GetDsValue(pDsDetail, "code", I)), Val(GetDsValue(pDsDetail, "Quantity", I)))
                            End If
                        End If
                    Case "HPIN"
                        Call m02Sales_UpdateHPIN(pAction, GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "VoucherNumber", I))
                    Case "ASST"
                        Call cls09Asset.Update_m09Asset(pDsHeader, pDsDetail, pAction, "ARIN", I)
                        Call cls09Asset.m09AssetAccountInfo_UpdateARIN(pDsHeader, pDsDetail, pAction, "ARIN", I)
                        Call cls21Hire.SalesUpdateRentalItems(pDsDetail, pAction, I)
                    Case "WOCL" : Call cls02Sales.m02Sales_UpdateWOCLUnclaim(GetDsValue(pDsDetail, "RefType"))
                    Case "LUMS"
                        If pAction.ToUpper = "U" Then
                            cls05LU.Accrual_ARINUpdate(GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsDetail, "AppliedBase", I), GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsDetail, "ItemSubCode", I), CDate(GetDsValue(pDsHeader, "SalesDate")), GetDsValue(pDsDetail, "Description", I), Val(GetDsValue(pDsHeader, "Code")), Val(GetDsValue(pDsDetail, "Code", I)), GetDsValue(pDsHeader, "DocuSubType"))
                        Else
                            cls05LU.Accrual_ARINReverse(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsDetail, "ItemSubCode", I), CDate(GetDsValue(pDsHeader, "SalesDate")), GetDsValue(pDsHeader, "DocuSubType"), Val(GetDsValue(pDsDetail, "Code", I)))
                        End If
                End Select

                If .Tables(0).Rows(I)!SONumber.ToString <> "" Then
                    If GetDsValue(pDsDetail, "SrcModule", I) = "QUOTE" Then
                        Call cls02So.QuoteCommitQuantity_AR(Val(GetDsValue(pDsDetail, "SoCode", I)))
                    Else
                        If pAction = "U" Then
                            'Update Sales Invoice -  Add    So_ Quantity Bill
                            Call cls02So.m02So_Bill(GetDsValue(pDsDetail, "SONumber", I), GetDsValue(pDsDetail, "RefType", I), Val(GetDsValue(pDsDetail, "Quantity", I)), Val(GetDsValue(pDsDetail, "ValueOriginal", I)), , Val(GetDsValue(pDsDetail, "SoCode", I)), GetDsValue(pDsHeader, "SourceCompany"))
                        Else
                            'Reverse Sales Invoice - Reduce SO_ Quantity Bill
                            Call cls02So.m02So_Bill(GetDsValue(pDsDetail, "SONumber", I), GetDsValue(pDsDetail, "RefType", I), -Val(GetDsValue(pDsDetail, "Quantity", I)), Val(GetDsValue(pDsDetail, "ValueOriginal", I)), , Val(GetDsValue(pDsDetail, "SoCode", I)), GetDsValue(pDsHeader, "SourceCompany"))
                        End If
                    End If
                End If
                cls00Connection.UpdateData("UPDATE m02SalesDet SET URCST='C' WHERE Code = " & GetDsValue(pDsDetail, "Code", I) & "  ", vpConnStr)
                'If pNoLoopSO Then 'Avoid Looping one by one
                '    If pLastRecord Then
                '        If .Tables(0).Rows(I)!SONumber.ToString <> "" Then
                '            If GetDsValue(pDsDetail, "SrcModule", I) = "QUOTE" Then
                '                Call cls02So.QuoteCommitQuantity_AR(Val(GetDsValue(pDsDetail, "SoCode", I)))
                '            Else
                '                If pAction = "U" Then
                '                    'Update Sales Invoice -  Add    So_ Quantity Bill
                '                    Call cls02So.m02So_Bill_LastRecordUpdate(pDsHeader, pDsDetail)
                '                Else
                '                    'Reverse Sales Invoice - Reduce SO_ Quantity Bill
                '                    Call cls02So.m02So_Bill_LastRecordUpdate(pDsHeader, pDsDetail)
                '                End If
                '            End If
                '        End If
                '    End If
                'Else
                '    If .Tables(0).Rows(I)!SONumber.ToString <> "" Then
                '        If GetDsValue(pDsDetail, "SrcModule", I) = "QUOTE" Then
                '            Call cls02So.QuoteCommitQuantity_AR(Val(GetDsValue(pDsDetail, "SoCode", I)))
                '        Else
                '            If pAction = "U" Then
                '                'Update Sales Invoice -  Add    So_ Quantity Bill
                '                Call cls02So.m02So_Bill(GetDsValue(pDsDetail, "SONumber", I), GetDsValue(pDsDetail, "RefType", I), Val(GetDsValue(pDsDetail, "Quantity", I)), Val(GetDsValue(pDsDetail, "ValueOriginal", I)), , Val(GetDsValue(pDsDetail, "SoCode", I)), GetDsValue(pDsHeader, "SourceCompany"))
                '            Else
                '                'Reverse Sales Invoice - Reduce SO_ Quantity Bill
                '                Call cls02So.m02So_Bill(GetDsValue(pDsDetail, "SONumber", I), GetDsValue(pDsDetail, "RefType", I), -Val(GetDsValue(pDsDetail, "Quantity", I)), Val(GetDsValue(pDsDetail, "ValueOriginal", I)), , Val(GetDsValue(pDsDetail, "SoCode", I)), GetDsValue(pDsHeader, "SourceCompany"))
                '            End If
                '        End If
                '    End If
                'End If
            End With
        Catch ex As Exception
            cls07Maintain.ErrorLog_Insert("ARIN", 0, ex.StackTrace & "ERROR MSG" & ex.Message, "Update_ARIN", "")
            Throw ex
        End Try
    End Sub

    Private Sub pPostInvoiceToMainCompany(ByVal pVoucherNumber As String, ByVal pRefType As String, ByVal pRefSqlCode As Decimal, ByVal pQuantity As Decimal)
        Dim vTempConnstr As String = vpConnStr
        Try
            cls00Connection.setConnStr(vpSqlServer, vpMainCompNo)
            If vpConnStrComp.Trim <> "" Then
                vpConnStr = vpConnStrComp
                Call pSetParameter()
                Dim tmp As String = cls00Common.pGetFiledValue("m02Sales", "GSTInclusive", "VoucherNumber", pVoucherNumber, vpConnStr)
                Dim GstInclusive As Boolean = IIf(tmp = "", False, tmp)
                Dim intSqlCode As Integer = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
                If intSqlCode <> 0 Then
                    Dim dsLength As DataSet = pGetTableFields("m02SalesDet", vpConnStr)
                    Dim Sequence As String = pNextSequence(pVoucherNumber)
                    Sequence = cls00Regional.String_Filter(Strings.Left(Sequence, pGetFieldLength(dsLength, "Sequence")))
                    Dim RefType As String = cls00Regional.String_Filter(Strings.Left(pRefType, pGetFieldLength(dsLength, "RefType")))
                    Dim LedgerCode As String = cls00Regional.String_Filter(Strings.Left(vppMainCompBillLedger, pGetFieldLength(dsLength, "LedgerCode")))
                    Dim quantity, AvgCost, UnitOriginal, AppliedOriginal, GstOriginal, valueOriginal, unitBase, AppliedBase, GstBase, ValueBase, TaxBase As Decimal
                    Dim costCode As String, ItemCode As String, Description As String = ""
                    costCode = vppZstockDefWhBranch
                    ItemCode = vppZstockDefLoca
                    AvgCost = 0
                    If RefType.Trim <> "" Then
                        AvgCost = Val(cls14Stock.m14Stock_SsLdgr(RefType))
                        Dim dsOnHand As New DataSet
                        dsOnHand = cls00Connection.getDataSet("select * from m14StockOnhand where StockID=N'" & cls00Regional.String_Filter(RefType) & "'")
                        If RowCount(dsOnHand) > 0 Then
                            ItemCode = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsOnHand, "stkloca"), pGetFieldLength(dsLength, "ItemCode")))
                            costCode = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsOnHand, "Location"), pGetFieldLength(dsLength, "costCode")))
                        End If
                        dsOnHand.Dispose()
                    End If
                    Dim GST As String = Strings.Left(cls00Common.pGetFiledValue("m02ChartOfAccounts", "GST", "LedgerCode", LedgerCode, vpConnStr), pGetFieldLength(dsLength, "Gst"))
                    Dim GSTRate As Decimal = Val(cls00Common.pGetFiledValue("m01TaxType", "TaxRatePct", "TaxType", GST, vpConnStr))

                    quantity = pQuantity

                    UnitOriginal = 0
                    If RefType.Trim <> "" And vppSubCompPriceLevel.Trim <> "" And vppSubCompPriceLevel.ToUpper >= "A" And vppSubCompPriceLevel.ToUpper <= "G" Then
                        Dim dsStock As New DataSet
                        dsStock = cls00Connection.getDataSet("select Price" & vppSubCompPriceLevel & ", Descrip1 from m14Stock where StockID=N'" & cls00Regional.String_Filter(RefType) & "'")
                        If RowCount(dsStock) > 0 Then
                            UnitOriginal = Val(GetDsValue(dsStock, "Price" & vppSubCompPriceLevel))
                            Description = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsStock, "Descrip1"), pGetFieldLength(dsLength, "Description")))
                        End If
                        dsStock.Dispose()
                    Else
                        UnitOriginal = Val(cls00Common.pGetFiledValue("m02salesdet", "UnitOriginal", "code", pRefSqlCode, vTempConnstr)) * Val(cls00Common.pGetValueBySQL("select top 1 autobillrate from m02AccSetup", "autobillrate", vTempConnstr)) / 100 / quantity
                    End If

                    unitBase = UnitOriginal
                    If GstInclusive Then
                        AppliedOriginal = UnitOriginal * quantity
                        GstOriginal = AppliedOriginal * GSTRate / (100 + GSTRate)
                        valueOriginal = AppliedOriginal - GstOriginal
                        AppliedBase = unitBase * quantity
                        GstBase = AppliedBase * GSTRate / (100 + GSTRate)
                        ValueBase = AppliedBase - GstBase
                        TaxBase = ValueBase
                    Else
                        valueOriginal = UnitOriginal * quantity
                        ValueBase = unitBase * quantity
                        TaxBase = ValueBase
                        GstOriginal = valueOriginal * GSTRate / 100
                        GstBase = ValueBase * GSTRate / 100
                        AppliedOriginal = valueOriginal + GstOriginal
                        AppliedBase = ValueBase + GstBase
                    End If
                    Dim SourceRef As String = cls00Regional.String_Filter(Strings.Left(pVoucherNumber, pGetFieldLength(dsLength, "Sequence")))
                    Dim RefSqlCode As Decimal = pRefSqlCode
                    Dim sqlStr As String = "update m02SalesDet set  AvgCost=" & AvgCost & ",ItemCode=N'" & ItemCode & "',Description=N'" & Description & "',costCode=N'" & costCode & "',RefType=N'" & RefType & "', LedgerCode=N'" & LedgerCode & "',SourceRef=N'" & SourceRef & "',RefSqlCode=" & RefSqlCode & ", Sequence=N'" & Sequence & "', Gst=N'" & GST & "', VoucherNumber=N'" & pVoucherNumber & "',SubCode='STCK',ExchangeRate=1,quantity=" & quantity & ",UnitOriginal=" & UnitOriginal & ", AppliedOriginal=" & AppliedOriginal & ", GstOriginal=" & GstOriginal & ", valueOriginal=" & valueOriginal & ", unitBase=" & unitBase & ", AppliedBase=" & AppliedBase & ", GstBase=" & GstBase & ", ValueBase=" & ValueBase & ", TaxBase=" & TaxBase & " where code=" & intSqlCode
                    cls00Connection.UpdateData(sqlStr)
                    Call cls00Common.pProcessNullFields("m02SalesDet", vpConnStr, "code=" & intSqlCode)
                End If

                Call cls02Sales.UpdateHeaderBASE_GST(pVoucherNumber)
                Call cls02GL.UpdateHeader(pVoucherNumber, "ARIN")
            End If
        Catch ex As Exception
            Throw ex
        Finally
            vpConnStr = vTempConnstr
            Call pSetParameter()
        End Try
    End Sub

    Public Sub m02Sales_GenerateMainCompInvoice(ByVal pDs02Sales As DataSet)
        Dim dsExists As DataSet = cls00Connection.getDataSet("SELECT 1 FROM m02SalesDet WHERE VoucherNumber=N'" & cls00Regional.String_Filter(GetDsValue(pDs02Sales, "VoucherNumber")) & "' And SubCode='STMC'")
        If RowCount(dsExists) <= 0 Then Exit Sub
        dsExists.Clear()
        dsExists.Dispose()

        Dim pMainCompInvoice As String = ""
        Dim vTempConnstr As String = vpConnStr
        Try
            cls00Connection.setConnStr(vpSqlServer, vpMainCompNo)
            If vpConnStrComp.Trim <> "" Then
                vpConnStr = vpConnStrComp

                Dim intSqlCode As Integer = 0
                Dim VoucherNumber As String = ""
                If GetDsValue(pDs02Sales, "MainCompInvoice") <> "" Then
                    intSqlCode = cls00Common.pGetSqlCode("m02Sales", "VoucherNumber", GetDsValue(pDs02Sales, "MainCompInvoice"), vpConnStr)
                End If
                If intSqlCode = 0 Then
                    intSqlCode = cls02Sales.InitSqlCode("m02Sales", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
                Else
                    VoucherNumber = GetDsValue(pDs02Sales, "MainCompInvoice")
                    cls00Connection.UpdateData("DELETE FROM m02SalesDet WHERE VoucherNumber='" & cls00Regional.String_Filter(VoucherNumber) & "'")
                End If
                If intSqlCode = 0 Then Exit Sub
                Call pSetParameter()

                Dim dsLength As New DataSet
                dsLength = pGetTableFields("m02Sales", vpConnStr)
                Dim DocPrefix As String = cls00Regional.String_Filter(Strings.Left(vppSlsInvDefPrefix, pGetFieldLength(dsLength, "DocPrefix")))

                Dim SalesDate As String = Today.ToString("dd/MM/yyyy")
                If IsDate(GetDsValue(pDs02Sales, "SalesDate")) Then
                    SalesDate = CDate(GetDsValue(pDs02Sales, "SalesDate")).ToString("dd/MM/yyyy")
                End If
                Dim CalendarPeriod As String = cls00Regional.String_Filter(Strings.Left(cls00Regional.Period_Calendar(SalesDate), pGetFieldLength(dsLength, "CalendarPeriod")))
                Dim GlPeriod As String = cls00Regional.String_Filter(Strings.Left(cls00Regional.Period_Accounting(CalendarPeriod), pGetFieldLength(dsLength, "GlPeriod")))
                If VoucherNumber = "" Then VoucherNumber = cls00DocControl.DocControl_Add(DocPrefix, vppDocWidthArin, CalendarPeriod)
                VoucherNumber = cls00Regional.String_Filter(Strings.Left(VoucherNumber, pGetFieldLength(dsLength, "VoucherNumber")))
                Dim ReferenceYour As String = cls00Regional.String_Filter(Strings.Left(GetDsValue(pDs02Sales, "VoucherNumber"), pGetFieldLength(dsLength, "ReferenceYour")))

                Dim WebCreateDeviceID As String = cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25))
                Dim STAFFID As String = cls00Regional.String_Filter(Strings.Left(vpStaffId, 25))
                Dim ENTRYDATE As String = "convert(datetime,'" & Now.ToString("dd/MM/yyyy HH:mm") & "',103)"
                Dim SourceCompany As String = cls00Regional.String_Filter(Strings.Left(vpCompanyNo, pGetFieldLength(dsLength, "SourceCompany")))
                Dim LedgerCode As String = cls00Regional.String_Filter(Strings.Left(vppMainCompSalesLedger, pGetFieldLength(dsLength, "LedgerCode")))
                Dim custCode As String = cls00Regional.String_Filter(Strings.Left(vppSubCompContactID, pGetFieldLength(dsLength, "custCode")))
                Dim ContactType, CustName, Dealer, SalesGrp, CompanyGroup, LocateGrp, CustAttention, StaffCode, SupportCode As String
                Dim ADDBlock, ADDNos, ADDFloor, ADDUnit, ADDBUILDING, ADDSTREET, ADDPOSTAL, ADDCITY, ADDState, ADDCOUNTRY, Telephone, Telephone2, Mobile, Fax, ADDRESS1 As String
                Dim Terms, DueDate, GST, Currency As String
                DueDate = SalesDate
                Dim GstInclusive As Boolean = False
                Dim vTermsDay, GSTRate, SequenceJump As Decimal
                vTermsDay = 0
                GSTRate = 0
                ContactType = ""
                CustName = ""
                Dealer = ""
                SalesGrp = "" : CompanyGroup = "" : LocateGrp = "" : CustAttention = "" : StaffCode = "" : SupportCode = ""
                If vppSlsInvDefIncharge = "S" Then StaffCode = cls00Regional.String_Filter(Strings.Left(vpStaffId, pGetFieldLength(dsLength, "StaffCode")))
                ADDBlock = "" : ADDNos = "" : ADDFloor = "" : ADDUnit = "" : ADDBUILDING = "" : ADDSTREET = "" : ADDPOSTAL = "" : ADDCITY = "" : ADDState = "" : ADDCOUNTRY = "" : Telephone = "" : Telephone2 = "" : Mobile = "" : Fax = "" : ADDRESS1 = ""
                Terms = "" : GST = "" : Currency = vppCurrAr
                SequenceJump = Format2Value(vppSlsInvJumpSeq)
                If SequenceJump = 0 Then SequenceJump = 10
                If custCode.Trim <> "" Then
                    Dim dsContact As New DataSet
                    dsContact = cls00Connection.getDataSet("select * from m03ContactMaster where ContID=N'" & cls00Regional.String_Filter(custCode) & "'")
                    If RowCount(dsContact) > 0 Then
                        ContactType = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "ContType"), pGetFieldLength(dsLength, "ContactType")))
                        CustName = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "ContName"), pGetFieldLength(dsLength, "CustName")))
                        Select Case GetDsValue(dsContact, "ContType").ToUpper
                            Case "COMPANY"
                                dsContact = cls00Connection.getDataSet("select * from m03Company where ID=N'" & cls00Regional.String_Filter(custCode) & "'")
                                If RowCount(dsContact) > 0 Then
                                    If GetDsValue(dsContact, "chkGSTInclusive") <> "" Then GstInclusive = GetDsValue(dsContact, "chkGSTInclusive")
                                    Dealer = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "Dealer"), pGetFieldLength(dsLength, "Dealer")))
                                    SalesGrp = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "SalesGrp"), pGetFieldLength(dsLength, "SalesGrp")))
                                    CompanyGroup = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "CompanyGroup"), pGetFieldLength(dsLength, "CompanyGroup")))
                                    LocateGrp = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "LocateGrp"), pGetFieldLength(dsLength, "LocateGrp")))
                                    CustAttention = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "ContactPerson"), pGetFieldLength(dsLength, "CustAttention")))
                                    If GetDsValue(dsContact, "Salesman") <> "" And vppSlsInvDefIncharge <> "S" Then
                                        StaffCode = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "Salesman"), pGetFieldLength(dsLength, "StaffCode")))
                                    End If
                                    If GetDsValue(dsContact, "InChargeID") <> "" And vppSlsInvDefSupport = "CS" Then
                                        SupportCode = GetDsValue(dsContact, "InChargeID")
                                    End If
                                    If GetDsValue(dsContact, "BillBlock") = "" And GetDsValue(dsContact, "BillNos") = "" _
                                              And GetDsValue(dsContact, "BillFloor") = "" And GetDsValue(dsContact, "BillUnit") = "" _
                                              And GetDsValue(dsContact, "BILLBUILDING") = "" And GetDsValue(dsContact, "BILLSTREET") = "" _
                                              And GetDsValue(dsContact, "BILLPOSTAL") = "" And GetDsValue(dsContact, "BILLCITY") = "" _
                                              And GetDsValue(dsContact, "BillState") = "" And GetDsValue(dsContact, "BILLCOUNTRY") = "" _
                                              And GetDsValue(dsContact, "BILLTelephone") = "" And GetDsValue(dsContact, "BILLFax") = "" And GetDsValue(dsContact, "BILLADDRESS1") = "" Then

                                        ADDBlock = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "ADDBlock"), pGetFieldLength(dsLength, "CustADDBlock")))
                                        ADDNos = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "ADDNos"), pGetFieldLength(dsLength, "CustADDNos")))
                                        ADDFloor = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "ADDFloor"), pGetFieldLength(dsLength, "CustADDFloor")))
                                        ADDUnit = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "ADDUnit"), pGetFieldLength(dsLength, "CustADDUnit")))
                                        ADDBUILDING = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "ADDBUILDING"), pGetFieldLength(dsLength, "CustADDBUILDING")))
                                        ADDSTREET = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "ADDSTREET"), pGetFieldLength(dsLength, "CustADDSTREET")))
                                        ADDPOSTAL = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "ADDPOSTAL"), pGetFieldLength(dsLength, "CustADDPOSTAL")))
                                        ADDCITY = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "ADDCITY"), pGetFieldLength(dsLength, "CustADDCITY")))
                                        ADDState = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "ADDState"), pGetFieldLength(dsLength, "CustADDState")))
                                        ADDCOUNTRY = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "ADDCOUNTRY"), pGetFieldLength(dsLength, "CustADDCOUNTRY")))
                                        Telephone = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "Telephone"), pGetFieldLength(dsLength, "CustTelephone")))
                                        Telephone2 = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "Telephone2"), pGetFieldLength(dsLength, "CustTelephone2")))
                                        Mobile = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "Mobile"), pGetFieldLength(dsLength, "CustMobile")))
                                        Fax = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "Fax"), pGetFieldLength(dsLength, "CustFax")))
                                        ADDRESS1 = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "ADDRESS1"), pGetFieldLength(dsLength, "CustADDRESS1")))
                                    Else
                                        ADDBlock = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "BillBlock"), pGetFieldLength(dsLength, "CustADDBlock")))
                                        ADDNos = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "BillNos"), pGetFieldLength(dsLength, "CustADDNos")))
                                        ADDFloor = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "BillFloor"), pGetFieldLength(dsLength, "CustADDFloor")))
                                        ADDUnit = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "BillUnit"), pGetFieldLength(dsLength, "CustADDUnit")))
                                        ADDBUILDING = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "BILLBUILDING"), pGetFieldLength(dsLength, "CustADDBUILDING")))
                                        ADDSTREET = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "BILLSTREET"), pGetFieldLength(dsLength, "CustADDSTREET")))
                                        ADDPOSTAL = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "BILLPOSTAL"), pGetFieldLength(dsLength, "CustADDPOSTAL")))
                                        ADDCITY = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "BILLCITY"), pGetFieldLength(dsLength, "CustADDCITY")))
                                        ADDState = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "BillState"), pGetFieldLength(dsLength, "CustADDState")))
                                        ADDCOUNTRY = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "BILLCOUNTRY"), pGetFieldLength(dsLength, "CustADDCOUNTRY")))
                                        Telephone = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "BILLTelephone"), pGetFieldLength(dsLength, "CustTelephone")))
                                        Telephone2 = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "BILLTelephone2"), pGetFieldLength(dsLength, "CustTelephone2")))
                                        Mobile = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "BillMobile"), pGetFieldLength(dsLength, "CustMobile")))
                                        Fax = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "BILLFax"), pGetFieldLength(dsLength, "CustFax")))
                                        ADDRESS1 = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "BILLADDRESS1"), pGetFieldLength(dsLength, "CustADDRESS1")))
                                    End If
                                    Terms = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "ArTerm"), pGetFieldLength(dsLength, "Terms")))
                                    If Terms.Trim <> "" Then
                                        Dim dsTerms As New DataSet
                                        dsTerms = cls00Connection.getDataSet("SELECT TERMSDAY  FROM m02Terms  where terms=N'" & cls00Regional.String_Filter(Terms) & "'")
                                        If RowCount(dsTerms) > 0 Then
                                            vTermsDay = Val(GetDsValue(dsTerms, "TERMSDAY"))
                                            DueDate = DateSerial(DateAndTime.Year(SalesDate), DateAndTime.Month(SalesDate), DateAndTime.Day(SalesDate) + vTermsDay).ToString("dd/MM/yyyy")

                                        End If
                                        dsTerms.Dispose()

                                    End If

                                    If vppGstRegNos.Trim <> "" Then
                                        If GetDsValue(dsContact, "SalesGST") <> "" Then
                                            GST = GetDsValue(dsContact, "SalesGST")
                                        Else
                                            If vppTaxCountry.ToUpper = "SINGAPORE" Then
                                                GST = "SR"

                                            ElseIf vppTaxCountry.ToUpper = "MALAYSIA" Then
                                                GST = "MY_SR"
                                            Else
                                                IIf(vppGstRegNos <> "", "SR", "")
                                            End If
                                        End If
                                    Else
                                        GST = ""
                                        GSTRate = 0
                                    End If
                                    If GetDsValue(dsContact, "ArCurrency").Trim = "" Then
                                        Currency = vppCurrAr
                                    Else
                                        Currency = GetDsValue(dsContact, "ArCurrency")
                                    End If
                                    Currency = cls00Regional.String_Filter(Strings.Left(Currency, pGetFieldLength(dsLength, "Currency")))
                                End If
                            Case "PERSON"
                                dsContact = cls00Connection.getDataSet("select * from m03Person where ID=N'" & cls00Regional.String_Filter(custCode) & "'")
                                If RowCount(dsContact) > 0 Then
                                    If GetDsValue(dsContact, "chkGSTInclusive") <> "" Then GstInclusive = GetDsValue(dsContact, "chkGSTInclusive")
                                    CustAttention = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "Name"), pGetFieldLength(dsLength, "CustAttention")))

                                    If vppGstRegNos.Trim <> "" Then
                                        If vppTaxCountry.ToUpper = "SINGAPORE" Then
                                            GST = "SR"
                                        ElseIf vppTaxCountry.ToUpper = "MALAYSIA" Then
                                            GST = "MY_SR"
                                        Else
                                            GST = ""
                                        End If
                                    Else
                                        GST = ""
                                        GSTRate = 0
                                    End If
                                    Currency = cls00Regional.String_Filter(Strings.Left(vppCurrAr, pGetFieldLength(dsLength, "Currency")))
                                    If GetDsValue(dsContact, "BillBlock") = "" And GetDsValue(dsContact, "BillNos") = "" _
                                              And GetDsValue(dsContact, "BillFloor") = "" And GetDsValue(dsContact, "BillUnit") = "" _
                                              And GetDsValue(dsContact, "BILLBUILDING") = "" And GetDsValue(dsContact, "BILLSTREET") = "" _
                                              And GetDsValue(dsContact, "BILLPOSTAL") = "" And GetDsValue(dsContact, "BILLCITY") = "" _
                                              And GetDsValue(dsContact, "BillState") = "" And GetDsValue(dsContact, "BILLCOUNTRY") = "" _
                                               And GetDsValue(dsContact, "BILLADDRESS1") = "" Then

                                        ADDBlock = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "ADDBlock"), pGetFieldLength(dsLength, "CustADDBlock")))
                                        ADDNos = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "ADDNos"), pGetFieldLength(dsLength, "CustADDNos")))
                                        ADDFloor = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "ADDFloor"), pGetFieldLength(dsLength, "CustADDFloor")))
                                        ADDUnit = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "ADDUnit"), pGetFieldLength(dsLength, "CustADDUnit")))
                                        ADDBUILDING = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "ADDBUILDING"), pGetFieldLength(dsLength, "CustADDBUILDING")))
                                        ADDSTREET = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "ADDSTREET"), pGetFieldLength(dsLength, "CustADDSTREET")))
                                        ADDPOSTAL = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "ADDPOSTAL"), pGetFieldLength(dsLength, "CustADDPOSTAL")))
                                        ADDCITY = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "ADDCITY"), pGetFieldLength(dsLength, "CustADDCITY")))
                                        ADDState = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "ADDState"), pGetFieldLength(dsLength, "CustADDState")))
                                        ADDCOUNTRY = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "ADDCOUNTRY"), pGetFieldLength(dsLength, "CustADDCOUNTRY")))
                                        Telephone = IIf(GetDsValue(dsContact, "TELHOME").Trim = "", GetDsValue(dsContact, "TelMobile"), GetDsValue(dsContact, "TELHOME").Trim & " " & GetDsValue(dsContact, "TelMobile").Trim)
                                        Telephone = cls00Regional.String_Filter(Strings.Left(Telephone, pGetFieldLength(dsLength, "CustTelephone")))
                                        Fax = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "TELFAX"), pGetFieldLength(dsLength, "CustFax")))
                                        ADDRESS1 = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "ADDRESS1"), pGetFieldLength(dsLength, "CustADDRESS1")))
                                        Terms = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "ArTerm"), pGetFieldLength(dsLength, "Terms")))
                                    Else
                                        ADDBlock = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "BillBlock"), pGetFieldLength(dsLength, "CustADDBlock")))
                                        ADDNos = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "BillNos"), pGetFieldLength(dsLength, "CustADDNos")))
                                        ADDFloor = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "BillFloor"), pGetFieldLength(dsLength, "CustADDFloor")))
                                        ADDUnit = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "BillUnit"), pGetFieldLength(dsLength, "CustADDUnit")))
                                        ADDBUILDING = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "BILLBUILDING"), pGetFieldLength(dsLength, "CustADDBUILDING")))
                                        ADDSTREET = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "BILLSTREET"), pGetFieldLength(dsLength, "CustADDSTREET")))
                                        ADDPOSTAL = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "BILLPOSTAL"), pGetFieldLength(dsLength, "CustADDPOSTAL")))
                                        ADDCITY = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "BILLCITY"), pGetFieldLength(dsLength, "CustADDCITY")))
                                        ADDState = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "BillState"), pGetFieldLength(dsLength, "CustADDState")))
                                        ADDCOUNTRY = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "BILLCOUNTRY"), pGetFieldLength(dsLength, "CustADDCOUNTRY")))
                                        Telephone = IIf(GetDsValue(dsContact, "TELHOME").Trim = "", GetDsValue(dsContact, "TelMobile"), GetDsValue(dsContact, "TELHOME").Trim & " " & GetDsValue(dsContact, "TelMobile").Trim)
                                        Telephone = cls00Regional.String_Filter(Strings.Left(Telephone, pGetFieldLength(dsLength, "CustTelephone")))
                                        Fax = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "TELFAX"), pGetFieldLength(dsLength, "CustFax")))
                                        ADDRESS1 = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "BILLADDRESS1"), pGetFieldLength(dsLength, "CustADDRESS1")))
                                        Terms = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsContact, "ArTerm"), pGetFieldLength(dsLength, "Terms")))
                                    End If
                                    If Terms.Trim <> "" Then
                                        Dim dsTerm As New DataSet
                                        dsTerm = cls00Connection.getDataSet("select TERMSDAY from m02Terms where Terms='" & cls00Regional.String_Filter(Terms) & "'")
                                        If RowCount(dsTerm) > 0 Then
                                            vTermsDay = Val(GetDsValue(dsTerm, "TERMSDAY"))
                                            DueDate = CDate(SalesDate).AddDays(vTermsDay).ToString("dd/MM/yyyy")
                                        End If
                                    End If
                                End If
                        End Select
                    End If
                End If
                Dim sqlStr As String = "update m02Sales set Currency=N'" & Currency & "', DocType='ARIN',ExchangeRate=1,PostStatus='O',GlStatus='O',SubmitStatus='O',ApprovalStatus='O',FS='O',SalesDate=convert(datetime,'" & SalesDate & "',103),LedgerCode=N'" & LedgerCode & "',DocPrefix=N'" & DocPrefix & "'"
                sqlStr = sqlStr & ",VoucherNumber=N'" & VoucherNumber & "',CalendarPeriod=N'" & CalendarPeriod & "',GlPeriod=N'" & GlPeriod & "',FilePeriod=N'" & CalendarPeriod & "',ReferenceYour=N'" & ReferenceYour & "',custCode=N'" & custCode & "',SourceCompany=N'" & SourceCompany & "'  "
                sqlStr = sqlStr & ",ContactType=N'" & ContactType & "', CustName=N'" & CustName & "', Dealer=N'" & Dealer & "', SalesGrp=N'" & SalesGrp & "', CompanyGroup=N'" & CompanyGroup & "', LocateGrp=N'" & LocateGrp & "', CustAttention=N'" & CustAttention & "', StaffCode=N'" & StaffCode & "', SupportCode=N'" & SupportCode & "'"
                sqlStr = sqlStr & ",CustADDBlock=N'" & ADDBlock & "', CustADDNos=N'" & ADDNos & "', CustADDFloor=N'" & ADDFloor & "', CustADDUnit=N'" & ADDUnit & "', CustADDBUILDING=N'" & ADDBUILDING & "', CustADDSTREET=N'" & ADDSTREET & "', CustADDPOSTAL=N'" & ADDPOSTAL & "', CustADDCITY=N'" & ADDCITY & "', CustADDState=N'" & ADDState & "', CustADDCOUNTRY=N'" & ADDCOUNTRY & "', CustTelephone=N'" & Telephone & "', CustTelephone2=N'" & Telephone2 & "', CustMobile=N'" & Mobile & "', CustFax=N'" & Fax & "', CustADDRESS1 =N'" & ADDRESS1 & "'"
                sqlStr = sqlStr & ",GstInclusive=" & IIf(GstInclusive, 1, 0) & ",TermsDay=" & vTermsDay & ", GSTRate=" & GSTRate & ", SequenceJump= " & SequenceJump & ",DueDate=convert(datetime,'" & DueDate & "',103)"
                sqlStr = sqlStr & ",STAFFID=N'" & STAFFID & "',ENTRYDATE=" & ENTRYDATE & ",LastAddEditStaff=N'" & STAFFID & "',LastAddEdit=" & ENTRYDATE & ",WebCreateDeviceID=N'" & WebCreateDeviceID & "',WebCreateSource='ZS',WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & WebCreateDeviceID & "', CreateDeviceID=N'" & WebCreateDeviceID & "', CreateSource='ZS', FlowFrom = 'ZS',  FlowTo = 'ZS',  EditSource = 'ZS',  LastEditDevice = '" & WebCreateDeviceID & "'   where code=" & intSqlCode
                cls00Connection.UpdateData(sqlStr)
                pMainCompInvoice = VoucherNumber
                Call cls00Common.pProcessNullFields("m02Sales", vpConnStr, "code=" & intSqlCode)
            End If
        Catch ex As Exception
            Throw ex
        Finally
            vpConnStr = vTempConnstr
            Call pSetParameter()
            cls00Connection.UpdateData("UPDATE m02Sales SET MainCompInvoice='" & cls00Regional.String_Filter(pMainCompInvoice) & "' WHERE Code=" & Val(GetDsValue(pDs02Sales, "Code")))
        End Try
    End Sub
    'finish
    Public Function pNextSequence(ByVal pVoucherNumber As String) As String
        Dim dsTemp As New DataSet
        pNextSequence = ""

        Try
            Dim pSeqJump As Decimal = Val(cls00Common.pGetFiledValue("m02Sales", "SequenceJump", "VoucherNumber", pVoucherNumber, vpConnStr))
            If pSeqJump = 0 Then pSeqJump = 10
            dsTemp = cls00Connection.getDataSet("SELECT MAX(CAST(REPLACE(Sequence,'-','') AS DECIMAL(18,0))) as M " &
                "FROM m02SalesDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' ", vpConnStr)
            If dsTemp.Tables(0).Rows.Count > 0 Then
                pNextSequence = Format(Val(GetDsValue(dsTemp, "M")) + pSeqJump, "000-000")
            Else
                pNextSequence = "000-000"
            End If
            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z02Sales.pNextSequence> " & ex.Message)
        End Try
    End Function

    Public Function m02Sales_CheckMainCompInvoice(ByVal pDs02Sales As DataSet) As Boolean
        m02Sales_CheckMainCompInvoice = False

        Dim dsExists As DataSet = cls00Connection.getDataSet("SELECT 1 FROM m02SalesDet WHERE VoucherNumber=N'" & cls00Regional.String_Filter(GetDsValue(pDs02Sales, "VoucherNumber")) & "' And SubCode='STMC'")
        If RowCount(dsExists) > 0 Then
            Dim pMainCompInvoice As String = ""
            Dim vTempConnstr As String = vpConnStr
            Try
                cls00Connection.setConnStr(vpSqlServer, vpMainCompNo)
                If vpConnStrComp.Trim <> "" Then
                    If cls00Common.pGetFiledValue("m02Sales", "PostStatus", "VoucherNumber", GetDsValue(pDs02Sales, "MainCompInvoice"), vpConnStrComp) = "P" Then
                        Throw New Exception("Please Reverse main company invoice " & GetDsValue(pDs02Sales, "MainCompInvoice") & " before amend this invoice !")
                        Exit Function
                    End If
                End If
            Catch ex As Exception
                Throw ex
            End Try
        End If
        dsExists.Clear()
        dsExists.Dispose()

        m02Sales_CheckMainCompInvoice = True
    End Function

    Private Sub pSetParameter()
        Try
            vppSlsInvDefIncharge = UCase(cls07Parameter.Parameter_Retrieve("SLSINV-DEF-INCHARGE"))
            vppCurrAr = cls07Parameter.Parameter_Retrieve("CURR-AR")
            vppSlsInvDefSupport = UCase(cls07Parameter.Parameter_Retrieve("SLSINV-DEF-SUPPORT"))
            vppGstRegNos = cls07Parameter.Parameter_Retrieve("GST-REG-NOS")
            vppTaxCountry = cls07Parameter.Parameter_Retrieve("TAX-COUNTRY")
            vppZstockDefWhBranch = UCase(cls07Parameter.Parameter_Retrieve("ZSTOCK-DEF-WHBRANCH"))
            vppZstockDefLoca = UCase(cls07Parameter.Parameter_Retrieve("ZSTOCK-DEF-LOCA"))
            vppSlsInvDefPrefix = UCase(cls07Parameter.Parameter_Retrieve("SLSINV-DEF-PREFIX"))
            vppDocWidthArin = IIf(cls07Parameter.Parameter_Retrieve("DOC-WIDTH-ARIN") = "", 6, Val(cls07Parameter.Parameter_Retrieve("DOC-WIDTH-ARIN")))
            vppSlsInvJumpSeq = cls07Parameter.Parameter_Retrieve("SLSINV-JUMP-SEQ")
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Private Function m02Sales_MaxSequence(ByVal pVoucherNumber As String) As Double
        Dim dsTemp As New DataSet
        m02Sales_MaxSequence = 0

        Try
            dsTemp = cls00Connection.getDataSet("SELECT MAX(CAST(REPLACE(Sequence,'-','') AS DECIMAL(18,0))) as M " &
                "FROM m02SalesDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' ", vpConnStr)

            If dsTemp.Tables(0).Rows.Count > 0 Then
                m02Sales_MaxSequence = Val(dsTemp.Tables(0).Rows(0)!M.ToString)
            Else
                m02Sales_MaxSequence = 0
            End If
            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z02Sales.m02Sales_MaxSequence> " & ex.Message)
        End Try
    End Function

    Public Function m02SalesDetItem_Exist(ByVal pVoucherNumber As String, ByVal pStockID As String) As Boolean
        Try
            Dim vSql As String
            Dim vRsTemp As New DataSet

            vSql = "SELECT * FROM m02SalesDetItem WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' " &
                "AND StockID = '" & cls00Regional.String_Filter(pStockID) & "' "

            vRsTemp = cls00Connection.getDataSet(vSql)

            If RowCount(vRsTemp) <= 0 Then
                m02SalesDetItem_Exist = False
            Else
                m02SalesDetItem_Exist = True
            End If

        Catch ex As Exception
            m02SalesDetItem_Exist = False
            Throw ex
        End Try
    End Function

    Public Function PostStatus(ByVal pVoucherNumber As String) As String
        Dim strSql As String
        Dim dsTemp As DataSet

        PostStatus = ""
        Try
            strSql = "SELECT PostStatus FROM m02Sales WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' "
            dsTemp = cls00Connection.getDataSet(strSql, vpConnStr)

            If dsTemp.Tables(0).Rows.Count > 0 Then
                PostStatus = dsTemp.Tables(0).Rows(0)!PostStatus.ToString
            End If

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            Throw ex
        End Try

    End Function

    Function Sales_ArBalance(ByVal vContactType As String, ByVal vCustCode As String) As Double


        Sales_ArBalance = 0

        Try
            Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT SUM(ValueBase+GstBase-ReceiptBase-CreditBase) AS ArBalance " &
                            "FROM m02Sales WHERE ContactType = '" & cls00Regional.String_Filter(vContactType) & "' AND " &
                            "CustCode = '" & cls00Regional.String_Filter(vCustCode) & "' AND PostStatus <> 'V' ", vpConnStr)

            If dsTmp.Tables(0).Rows.Count > 0 Then
                Sales_ArBalance = Val(dsTmp.Tables(0).Rows(0)!ArBalance.ToString)
            End If

            If vppIncludeSoToCreditControl Then
                dsTmp.Clear()
                dsTmp = cls00Connection.getDataSet("SELECT A.CalendarPeriod, A.Currency, SUM(A.ValueOriginal) As ValueOriginal FROM (" &
                                                   "SELECT A.CalendarPeriod, A.Currency, " &
                                                   "(B.QuantityOrder-IsNull((SELECT SUM(E.QUANTITY) FROM m02Sales D INNER JOIN m02SalesDet E ON D.VoucherNumber=E.VoucherNumber WHERE (D.PostStatus='O' or D.postStatus='P') And E.SoCode=B.Code), 0))/B.QuantityOrder*B.ValueOriginal As ValueOriginal " &
                                                   "FROM m02So A INNER JOIN m02SoDet B ON A.SoNumber=B.SoNumber " &
                                                   "WHERE A.PostStatus IN ('O', 'P') And A.BillStatus <> 'Y' and A.CloseStatus<>'C' And B.QuantityOrder<>0 And ContactType='" & cls00Regional.String_Filter(vContactType) & "' " &
                                                   "And CustCode='" & cls00Regional.String_Filter(vCustCode) & "' " &
                                                   ") A WHERE A.ValueOriginal<>0 GROUP BY A.CalendarPeriod, A.Currency")
                For i = 0 To RowCount(dsTmp) - 1
                    Dim ExRate As Decimal = 1
                    If cls00Regional.Period_Valid(GetDsValue(dsTmp, "CalendarPeriod", i)) Then
                        ExRate = cls00Regional.Currency_RateWithNewCurrRateOption(GetDsValue(dsTmp, "Currency", i), Val(Strings.Left(GetDsValue(dsTmp, "CalendarPeriod", i), 4)), Val(Strings.Right(GetDsValue(dsTmp, "CalendarPeriod", i), 2)), "", False)
                        If ExRate = 0 Then ExRate = 1
                    End If

                    Sales_ArBalance += Val(GetDsValue(dsTmp, "ValueOriginal", i)) * ExRate
                Next
            End If

            dsTmp.Clear()
            dsTmp.Dispose()
        Catch ex As Exception
            MsgBox("<z02Sales.Sales_ArBalance> " & ex.Message)
        End Try
    End Function

    Function m02Terms_Exist(ByVal pTerms As String) As Boolean
        m02Terms_Exist = False
        vpSearchItem1 = ""
        vpSearchItem2 = ""

        If pTerms.Trim = "" Then Return False

        Dim ds02Terms As DataSet
        ds02Terms = cls00Connection.getDataSet("SELECT * FROM m02Terms WHERE Terms LIKE '%" & Trim$(cls00Regional.String_Filter(pTerms)) & "%' order by Terms ", vpConnStr)

        Try
            With ds02Terms
                If .Tables(0).Rows.Count > 0 Then
                    vpSearchItem1 = .Tables(0).Rows(0)!Terms.ToString
                    vpSearchItem2 = Val(.Tables(0).Rows(0)!TermsDay.ToString)
                    m02Terms_Exist = True
                End If
            End With
        Catch ex As Exception
            MsgBox("<z02Sales.m02Terms_Exist> " & ex.Message)
        End Try
    End Function
    ' Use a function to control the LedgerGroup Selection and can be share by other calling function
    Public Sub m02SalesDet_SelectLedgerGroup(ByRef pGroupID As String, ByRef pGrpDetID As String, ByRef pGrpDetStr As String, ByVal pLedgerCode As String, ByVal pSubLedgerCode As String)
        Try
            If cls02GL.COAGroupExist(pLedgerCode, pSubLedgerCode) = True Then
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
            MsgBox("<z02Sales.m02SalesDet_SelectLedgerGroup> " & ex.Message)
        End Try
    End Sub
    ' Update GstBase, ValueBase of Header
    Public Sub UpdateHeaderBASE_GST(ByVal pVoucherNumber As String)
        If pVoucherNumber = "" Then Exit Sub

        Dim dsSalesHeaderInfo As New DataSet
        Try
            dsSalesHeaderInfo = cls00Connection.getDataSet("SELECT * FROM m02Sales WHERE VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "' ")
            If dsSalesHeaderInfo.Tables(0).Rows.Count <= 0 Then Exit Sub

            ' Only recalculate GST if the parameter is SET to Y
            vppSlsInvRecalGst = ""
            Dim dsPara As New DataSet
            dsPara = cls00Connection.getDataSet("select value from m07Parameter where name='SLSINV-RECAL-GST' ")
            If RowCount(dsPara) > 0 Then
                vppSlsInvRecalGst = UCase(GetDsValue(dsPara, "value"))
            End If
            If vppSlsInvRecalGst <> "Y" Then Exit Sub
            If GetDsValue(dsSalesHeaderInfo, "PostStatus") = "P" Then Exit Sub 'ST201407-000163 do not recaculate is status is P

            If IIf(GetDsValue(dsSalesHeaderInfo, "GSTInclusive") = "", False, GetDsValue(dsSalesHeaderInfo, "GSTInclusive")) Then
                CalIncGST(dsSalesHeaderInfo, pVoucherNumber)
            Else
                CalExcludeGST(dsSalesHeaderInfo, pVoucherNumber)
            End If
            'Dim strVoucherNumber As String = ""

            dsSalesHeaderInfo.Clear()
            dsSalesHeaderInfo.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub RecalAmountForPatchOnly(ByVal pVoucherNumber As String)
        Dim dsSalesHeaderInfo As DataSet = cls00Connection.getDataSet("SELECT * FROM m02Sales WHERE VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "' ")

        If IIf(GetDsValue(dsSalesHeaderInfo, "GSTInclusive") = "", False, GetDsValue(dsSalesHeaderInfo, "GSTInclusive")) Then
            CalIncGST(dsSalesHeaderInfo, pVoucherNumber)
        Else
            CalExcludeGST(dsSalesHeaderInfo, pVoucherNumber)
        End If

        dsSalesHeaderInfo.Clear()
        dsSalesHeaderInfo.Dispose()
    End Sub

    Private Sub CalIncGST(ByVal dsSalesHeaderInfo As DataSet, ByVal pVoucherNumber As String)
        Dim TtlSRAppliedOriginal As Decimal, TtlSRAppliedBased As Decimal, dblAppliedBaseDiff As Decimal, dblAppliedBaseEx As Decimal
        Dim dblGstRate As Decimal, CalcGstOriginal As Decimal, CalGSTBase As Decimal, CalGSTdiffOriginal As Decimal, CalGSTDiffBase As Decimal
        Dim CalValueBase As Decimal, CalValueOriginal As Decimal, CalDiffValueBase As Decimal, CalDiffValueOrig As Decimal
        Dim dblNSRValueOriginal As Decimal, dblNSRValueBase As Decimal
        Dim dsTemp As DataSet

        Try
            '1 get Total SR Sales 
            Dim strSlsDet As String
            If vppchkGenInvSummarizedSingleLine Then
                strSlsDet = "select sum(appliedoriginal) SumSRAppliedOriginal, sum(appliedbase)  SumSRAppliedBase from m02SalesDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' AND GST In ('SR', 'MY_SR') AND Subcode<>'TKSU' AND IsNull(TkConDiscountMethod,'')<>'DISC DUE' "
            Else
                strSlsDet = "select sum(appliedoriginal) SumSRAppliedOriginal, sum(appliedbase)  SumSRAppliedBase from m02SalesDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' AND (GST In ('SR', 'MY_SR') OR GST In (SELECT TaxType FROM m01TaxType WHERE TaxCode IN ('STD','SR') AND Country='SINGAPORE_C.TAX')) "
            End If
            Dim dsSalesDet As DataSet = cls00Connection.getDataSet(strSlsDet, vpConnStr)
            If RowCount(dsSalesDet) > 0 Then
                TtlSRAppliedOriginal = Val(GetDsValue(dsSalesDet, "SumSRAppliedOriginal", 0))
                TtlSRAppliedBased = Val(GetDsValue(dsSalesDet, "SumSRAppliedBase", 0))
            End If

            ' exchange diff
            dblAppliedBaseEx = cls00Regional.Number_Round(TtlSRAppliedOriginal * Val(dsSalesHeaderInfo.Tables(0).Rows(0)!ExchangeRate.ToString), 2)
            dblAppliedBaseDiff = cls00Regional.Number_Round(dblAppliedBaseEx - TtlSRAppliedBased, 2)

            If dblAppliedBaseDiff <> 0 Then
                If vppchkGenInvSummarizedSingleLine Then
                    dsTemp = cls00Connection.getDataSet("SELECT Code FROM m02SalesDet WHERE VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "' AND GST In ('SR', 'MY_SR') AND Subcode<>'TKSU' AND IsNull(TkConDiscountMethod,'')<>'DISC DUE' ")
                Else
                    dsTemp = cls00Connection.getDataSet("SELECT Code FROM m02SalesDet WHERE VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "' AND (GST In ('SR', 'MY_SR') OR GST In (SELECT TaxType FROM m01TaxType WHERE TaxCode IN ('STD','SR') AND Country='SINGAPORE_C.TAX')) ")
                End If
                If dsTemp.Tables(0).Rows.Count > 0 Then
                    cls00Connection.UpdateData("UPDATE m02SalesDet SET ValueBase=  ValueBase + " & dblAppliedBaseDiff & " ,  appliedbase = appliedbase + " & dblAppliedBaseDiff &
                                               " , TaxBase = TaxBase +  " & dblAppliedBaseDiff & "  WHERE Code =" & dsTemp.Tables(0).Rows(0)!code.ToString & " ")
                End If
                dsTemp.Clear()
                dsTemp.Dispose()
                TtlSRAppliedBased = TtlSRAppliedBased + dblAppliedBaseDiff
            End If

            '2 calculate GST
            If Val(dsSalesHeaderInfo.Tables(0).Rows(0)!GSTRate.ToString) <> 0 Then
                ' Calculate GST Base using SlsInv Header GST Rate
                dblGstRate = Val(dsSalesHeaderInfo.Tables(0).Rows(0)!GSTRate.ToString)
            Else
                dblGstRate = cls00GST.m02Period_GstRate(dsSalesHeaderInfo.Tables(0).Rows(0)!CalendarPeriod.ToString)

                If dblGstRate = 0 Then
                    dblGstRate = vppGstSrRate
                End If
            End If
            CalcGstOriginal = cls00Regional.Number_Round(TtlSRAppliedOriginal * dblGstRate / (100 + dblGstRate), 2)
            CalGSTBase = cls00Regional.Number_Round((TtlSRAppliedBased + dblAppliedBaseDiff) * dblGstRate / (100 + dblGstRate), 2)

            If vppchkGenInvSummarizedSingleLine Then
                dsTemp = cls00Connection.getDataSet("select sum(GSTBase) GSTBase,  sum(GSTOriginal) GSTOriginal from m02SalesDet where VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' AND GST In ('SR', 'MY_SR') AND Subcode 'TKSU' AND IsNull(TkConDiscountMethod,'')<>'DISC DUE' ")
            Else
                dsTemp = cls00Connection.getDataSet("select sum(GSTBase) GSTBase,  sum(GSTOriginal) GSTOriginal from m02SalesDet where VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' AND (GST In ('SR', 'MY_SR') OR GST In (SELECT TaxType FROM m01TaxType WHERE TaxCode IN ('STD','SR') AND Country='SINGAPORE_C.TAX')) ")
            End If
            If RowCount(dsTemp) > 0 Then
                CalGSTDiffBase = CalGSTBase - Val(GetDsValue(dsTemp, "GSTBase", 0))
                CalGSTdiffOriginal = CalcGstOriginal - Val(GetDsValue(dsTemp, "GSTOriginal", 0))
                dsTemp.Clear()
                dsTemp.Dispose()
            End If

            If CalGSTDiffBase <> 0 Or CalGSTdiffOriginal <> 0 Then
                If vppchkGenInvSummarizedSingleLine Then
                    dsTemp = cls00Connection.getDataSet("SELECT Code FROM m02SalesDet WHERE VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "' AND GST In ('SR', 'MY_SR') AND Subcode<>'TKSU' AND IsNull(TkConDiscountMethod,'')<>'DISC DUE' ")
                Else
                    dsTemp = cls00Connection.getDataSet("SELECT Code FROM m02SalesDet WHERE VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "' AND (GST In ('SR', 'MY_SR') OR GST In (SELECT TaxType FROM m01TaxType WHERE TaxCode IN ('STD','SR') AND Country='SINGAPORE_C.TAX')) ")
                End If
                If dsTemp.Tables(0).Rows.Count > 0 Then
                    cls00Connection.UpdateData("UPDATE m02SalesDet SET GSTBase=  GSTBase + " & CalGSTDiffBase & " , GSTOriginal = GSTOriginal + " & CalGSTdiffOriginal &
                                               " WHERE Code =" & dsTemp.Tables(0).Rows(0)!code.ToString & " ")
                End If
                dsTemp.Clear()
                dsTemp.Dispose()
            End If

            cls00Connection.UpdateData("UPDATE m02Sales set GSTBase = " & CalGSTBase + CalGSTDiffBase & ", GSTOriginal = " & CalcGstOriginal + CalGSTdiffOriginal & " WHERE VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "' ")

            '3 calculate ValueBase
            Dim dsNSRSalesDet As DataSet
            If vppchkGenInvSummarizedSingleLine Then
                dsNSRSalesDet = cls00Connection.getDataSet("select SUM(ValueOriginal) SumNSRValueOriginal, Sum(ValueBase)  SumNSRValueBase FROM m02salesDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' AND GST Not In ('SR', 'MY_SR') AND Subcode<>'TKSU' AND IsNull(TkConDiscountMethod,'')<>'DISC DUE' ")
            Else
                dsNSRSalesDet = cls00Connection.getDataSet("select SUM(ValueOriginal) SumNSRValueOriginal, Sum(ValueBase)  SumNSRValueBase FROM m02salesDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' AND GST Not In ('SR', 'MY_SR') ")
            End If

            If RowCount(dsNSRSalesDet) > 0 Then
                dblNSRValueOriginal = Val(GetDsValue(dsNSRSalesDet, "SumNSRValueOriginal", 0))
                dblNSRValueBase = Val(GetDsValue(dsNSRSalesDet, "SumNSRValueBase", 0))
            End If

            CalValueOriginal = TtlSRAppliedOriginal - CalcGstOriginal + dblNSRValueOriginal
            CalValueBase = TtlSRAppliedBased - CalGSTBase + dblNSRValueBase

            If vppchkGenInvSummarizedSingleLine Then
                dsTemp = cls00Connection.getDataSet("select sum(ValueOriginal) ValueOriginal,  sum(ValueBase) ValueBase from m02SalesDet WHERE VoucherNumber = '" & pVoucherNumber & "' AND GST In ('SR', 'MY_SR') AND Subcode<>'TKSU' AND IsNull(TkConDiscountMethod,'')<>'DISC DUE' ")
            Else
                dsTemp = cls00Connection.getDataSet("select sum(ValueOriginal) ValueOriginal,  sum(ValueBase) ValueBase from m02SalesDet WHERE VoucherNumber = '" & pVoucherNumber & "' AND (GST In ('SR', 'MY_SR') OR GST In (SELECT TaxType FROM m01TaxType WHERE TaxCode IN ('STD','SR') AND Country='SINGAPORE_C.TAX')) ")
            End If
            If RowCount(dsTemp) > 0 Then
                CalDiffValueBase = CalValueBase - Val(GetDsValue(dsTemp, "ValueBase", 0)) - dblNSRValueBase
                CalDiffValueOrig = CalValueOriginal - Val(GetDsValue(dsTemp, "ValueOriginal", 0)) - dblNSRValueOriginal
                dsTemp.Clear()
                dsTemp.Dispose()
            End If

            '4 update diff to details
            If CalDiffValueBase <> 0 Or CalDiffValueOrig <> 0 Then
                If vppchkGenInvSummarizedSingleLine Then
                    dsTemp = cls00Connection.getDataSet("SELECT Code FROM m02SalesDet WHERE VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "' AND GST In ('SR', 'MY_SR') AND Subcode<>'TKSU' AND IsNull(TkConDiscountMethod,'')<>'DISC DUE' ")
                Else
                    dsTemp = cls00Connection.getDataSet("SELECT Code FROM m02SalesDet WHERE VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "' AND (GST In ('SR', 'MY_SR') OR GST In (SELECT TaxType FROM m01TaxType WHERE TaxCode IN ('STD','SR') AND Country='SINGAPORE_C.TAX')) ")
                End If
                If dsTemp.Tables(0).Rows.Count > 0 Then
                    cls00Connection.UpdateData("UPDATE m02SalesDet SET ValueOriginal=  ValueOriginal + " & CalDiffValueOrig & " , ValueBase = ValueBase + " & CalDiffValueBase &
                                               ",TaxBase = ValueBase + " & CalDiffValueBase & " WHERE Code =" & dsTemp.Tables(0).Rows(0)!code.ToString & " ")
                End If
                dsTemp.Clear()
                dsTemp.Dispose()
            End If


            cls00Connection.UpdateData("UPDATE m02Sales SET ValueBase = " & CalValueBase & ", ValueOriginal = " & CalValueOriginal & " WHERE VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "' ")

        Catch ex As Exception
            Throw ex
        End Try

    End Sub

    Private Sub CalExcludeGST(ByVal dsSalesHeaderInfo As DataSet, ByVal pVoucherNumber As String)
        Try
            Dim dblTaxBaseSR As Double, dblGstBaseSR As Double, dblGstBase As Double, dblGstBaseDiff As Double, dblAppliedBase As Double, dblGstRate As Double
            Dim dblValueOriginal As Double, dblValueBaseEx As Double, dblValueBase As Double, dblValueBaseDiff As Double

            Dim dsTemp As New DataSet
            ' 1, Retrieve ValueOriginal
            dblValueOriginal = 0

            dsTemp = cls00Connection.getDataSet("SELECT SUM(ValueOriginal) as ValueOriginalSUM FROM m02SalesDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' ")
            If dsTemp.Tables(0).Rows.Count > 0 Then dblValueOriginal = Val(dsTemp.Tables(0).Rows(0)!ValueOriginalSUM.ToString)

            dsTemp.Clear()
            dsTemp.Dispose()

            ' 2, Cal Value Base
            dblValueBaseEx = cls00Regional.Number_Round(dblValueOriginal * Val(dsSalesHeaderInfo.Tables(0).Rows(0)!ExchangeRate.ToString), 2)

            ' 3, Retrieve ValueBase
            dblValueBase = 0
            dsTemp = cls00Connection.getDataSet("SELECT SUM(ValueBase) AS ValueBaseSUM FROM m02SalesDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' ")

            If dsTemp.Tables(0).Rows.Count > 0 Then dblValueBase = Val(dsTemp.Tables(0).Rows(0)!ValueBaseSUM.ToString)

            dsTemp.Clear()
            dsTemp.Dispose()

            ' 4, Cal Value Base Diff
            dblValueBaseDiff = cls00Regional.Number_Round(dblValueBaseEx - dblValueBase, 2)

            If dblValueBaseDiff <> 0 Then
                If vppchkGenInvSummarizedSingleLine Then
                    dsTemp = cls00Connection.getDataSet("SELECT Code FROM m02SalesDet WHERE VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "' AND GST In ('SR', 'MY_SR') AND Subcode<>'TKSU' AND IsNull(TkConDiscountMethod,'')<>'DISC DUE' ")
                Else
                    dsTemp = cls00Connection.getDataSet("SELECT Code FROM m02SalesDet WHERE VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "' AND (GST In ('SR', 'MY_SR') OR GST In (SELECT TaxType FROM m01TaxType WHERE TaxCode IN ('STD','SR') AND Country='SINGAPORE_C.TAX')) ")
                End If

                If dsTemp.Tables(0).Rows.Count > 0 Then
                    cls00Connection.UpdateData("UPDATE m02SalesDet SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', ValueBase = ValueBase + " & dblValueBaseDiff & " , TaxBase = TaxBase +  " & dblValueBaseDiff & "  WHERE Code =" & dsTemp.Tables(0).Rows(0)!code.ToString & " ")
                Else
                    dsTemp.Clear()
                    dsTemp = cls00Connection.getDataSet("SELECT Code FROM m02SalesDet WHERE VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "'")

                    If dsTemp.Tables(0).Rows.Count > 0 Then
                        cls00Connection.UpdateData("UPDATE m02SalesDet SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', ValueBase = ValueBase + " & dblValueBaseDiff & " ,TaxBase = TaxBase +  " & dblValueBaseDiff & " where code =" & dsTemp.Tables(0).Rows(0)!code.ToString & " ")
                    End If
                End If

                dsTemp.Clear()
                dsTemp.Dispose()
            End If

            ' 1, Retrieve Tax Base
            dblTaxBaseSR = 0
            dblAppliedBase = 0
            dblGstRate = 0
            If vppchkGenInvSummarizedSingleLine Then
                dsTemp = cls00Connection.getDataSet("SELECT SUM(TaxBase) AS TaxBaseSR, SUM(AppliedBase) As AppliedBased FROM m02SalesDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' AND GST In ('SR', 'MY_SR') AND Subcode<>'TKSU' AND IsNull(TkConDiscountMethod,'')<>'DISC DUE' ")
            Else
                dsTemp = cls00Connection.getDataSet("SELECT SUM(TaxBase) AS TaxBaseSR, SUM(AppliedBase) As AppliedBased FROM m02SalesDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' AND (GST In ('SR', 'MY_SR') OR GST In (SELECT TaxType FROM m01TaxType WHERE TaxCode IN ('STD','SR') AND Country='SINGAPORE_C.TAX')) ")
            End If

            If dsTemp.Tables(0).Rows.Count > 0 Then dblTaxBaseSR = Val(dsTemp.Tables(0).Rows(0)!TaxBaseSR.ToString) : dblAppliedBase = Val(dsTemp.Tables(0).Rows(0)!AppliedBased.ToString)

            dsTemp.Clear()
            dsTemp.Dispose()

            ' 2, Cal Gst Base
            If Val(dsSalesHeaderInfo.Tables(0).Rows(0)!GSTRate.ToString) <> 0 Then
                ' Calculate GST Base using SlsInv Header GST Rate
                dblGstRate = Val(dsSalesHeaderInfo.Tables(0).Rows(0)!GSTRate.ToString)
            Else
                dblGstRate = cls00GST.m02Period_GstRate(dsSalesHeaderInfo.Tables(0).Rows(0)!CalendarPeriod.ToString)

                If dblGstRate = 0 Then
                    dblGstRate = vppGstSrRate
                End If
            End If
            If IIf(GetDsValue(dsSalesHeaderInfo, "GSTInclusive") = "", False, GetDsValue(dsSalesHeaderInfo, "GSTInclusive")) Then
                dblGstBaseSR = cls00Regional.Number_Round(dblAppliedBase * dblGstRate / (100 + dblGstRate), 2)
            Else
                dblGstBaseSR = cls00Regional.Number_Round(dblTaxBaseSR * dblGstRate / 100, 2)
            End If


            ' 3, Retrieve ValueBase
            dblGstBase = 0
            dsTemp = cls00Connection.getDataSet("SELECT SUM(GstBase) as GstBase FROM m02SalesDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' ")

            If dsTemp.Tables(0).Rows.Count > 0 Then dblGstBase = Val(dsTemp.Tables(0).Rows(0)!GSTBase.ToString)

            ' 4, Cal Gst Diff
            dblGstBaseDiff = cls00Regional.Number_Round(dblGstBaseSR - dblGstBase, 2)

            dsTemp.Clear()
            dsTemp.Dispose()

            If dblGstBaseDiff <> 0 Or dblValueBaseDiff <> 0 Then
                If vppchkGenInvSummarizedSingleLine Then
                    dsTemp = cls00Connection.getDataSet("SELECT code,Currency FROM m02SalesDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' AND GST In ('SR', 'MY_SR') AND Subcode<>'TKSU' AND IsNull(TkConDiscountMethod,'')<>'DISC DUE' ")
                Else
                    dsTemp = cls00Connection.getDataSet("SELECT code,Currency FROM m02SalesDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' AND (GST In ('SR', 'MY_SR') OR GST In (SELECT TaxType FROM m01TaxType WHERE TaxCode IN ('STD','SR') AND Country='SINGAPORE_C.TAX')) ")
                End If

                If dsTemp.Tables(0).Rows.Count > 0 Then
                    cls00Connection.UpdateData("UPDATE m02SalesDet SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', GSTBase = GSTBase + " & dblGstBaseDiff & " WHERE Code =" & dsTemp.Tables(0).Rows(0)!code.ToString & " ")

                    If dsTemp.Tables(0).Rows(0)!Currency.ToString = vppCurrBase Or dsTemp.Tables(0).Rows(0)!Currency.ToString = "" Then
                        cls00Connection.UpdateData("UPDATE m02SalesDet SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', GSTOriginal = GSTBase WHERE Code =" & dsTemp.Tables(0).Rows(0)!code.ToString & " ")
                    End If
                End If
            End If

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    'finish
    Function Sales_Exist(ByVal vVoucherNumber As String) As Boolean
        Try
            Dim Ds As New DataSet
            Ds = cls00Connection.getDataSet("SELECT * FROM m02Sales WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "' AND PostStatus <> 'V'", vpConnStr)
            If Ds.Tables(0).Rows.Count <= 0 Then
                Sales_Exist = False
            Else
                Sales_Exist = True
            End If
            Ds.Clear()
            Ds.Dispose()
        Catch ex As Exception
            MsgBox("<z02Sales.Sales_Exist> " & ex.Message)
            Sales_Exist = False
        End Try
    End Function
    'finish
    Function Sales_Balance_Exist(ByVal vVoucherNumber As String) As Boolean
        Try
            Dim Ds As New DataSet
            Ds = cls00Connection.getDataSet("SELECT * FROM m02Sales WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "' AND PostStatus <> 'V' AND BalanceBase <> 0", vpConnStr)

            If Ds.Tables(0).Rows.Count <= 0 Then
                Sales_Balance_Exist = False
            Else
                Sales_Balance_Exist = True
            End If

            Ds.Clear()
            Ds.Dispose()

        Catch ex As Exception
            MsgBox("<z02Sales.Sales_Balance_Exist> " & ex.Message)
            Sales_Balance_Exist = False
        End Try
    End Function
    'finish
    Public Sub Sales_RecalculateHeader_Recv_Jrnv(ByVal vVoucherNumber As String)
        Try
            Dim vDs02Sales As New DataSet
            Dim vSql As String

            'Recv Detail
            vSql = "UPDATE m02Sales SET ReceiptBase = (SELECT SUM(isnull(A.ValueBase,0)+isnull(A.GstBase,0)) FROM m02RecvDet A, m02Recv B WHERE " &
                "A.VoucherNumber=B.VoucherNumber AND A.SubCode = 'ARIN'  AND A.RefType = m02Sales.VoucherNumber AND " &
                "B.PostStatus = 'P' ) WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "' "
            If cls00Connection.UpdateData(vSql, vpConnStr) = False Then Throw New Exception(" update ARIN error!")

            vSql = "UPDATE m02Sales SET ReceiptOriginal = (SELECT SUM(isnull(A.ValueOriginal,0)+isnull(A.GstOriginal,0)) FROM m02RecvDet A, m02Recv B WHERE " &
                "A.VoucherNumber=B.VoucherNumber AND A.SubCode = 'ARIN' AND A.RefType = m02Sales.VoucherNumber AND " &
                "B.PostStatus = 'P' ) WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "' "
            If cls00Connection.UpdateData(vSql, vpConnStr) = False Then Throw New Exception(" update ARIN error!")

            'Jrnv Detail
            vSql = "UPDATE m02Sales SET CreditBase = (SELECT SUM(isnull(A.CreditBase,0)-isnull(A.DebitBase,0)) FROM m02JrnvDet A, m02Jrnv B WHERE " &
                "A.VoucherNumber=B.VoucherNumber AND A.Sub = 'ARIN' AND A.RefType = m02Sales.VoucherNumber AND " &
                "B.PostStatus = 'P' ) WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "' "
            If cls00Connection.UpdateData(vSql, vpConnStr) = False Then Throw New Exception(" update ARIN error!")

            vSql = "UPDATE m02Sales SET CreditOriginal = (SELECT SUM(isnull(A.CreditOriginal,0)-isnull(A.DebitOriginal,0)) FROM m02JrnvDet A, m02Jrnv B WHERE " &
                "A.VoucherNumber=B.VoucherNumber AND A.Sub = 'ARIN' AND A.RefType = m02Sales.VoucherNumber AND " &
                "B.PostStatus = 'P' ) WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "' "
            If cls00Connection.UpdateData(vSql, vpConnStr) = False Then Throw New Exception(" update ARIN error!")

            'SALES COSTVALUE
            vSql = "UPDATE m02Sales SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', COSTVALUE = (SELECT SUM(isnull(A.COSTVALUE,0)) FROM M02SALESDET A, M02SALES B WHERE " &
                "A.VoucherNumber=B.VoucherNumber AND B.PostStatus = 'P' and A.VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "' ) WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "' "
            If cls00Connection.UpdateData(vSql, vpConnStr) = False Then Throw New Exception(" update ARIN COSTVALUE error!")


            vDs02Sales = cls00Connection.getDataSet("SELECT * FROM m02Sales WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "'", vpConnStr)
            If vDs02Sales.Tables(0).Rows.Count > 0 Then
                Dim DblReceiptBase As Double, DblReceiptOriginal As Double, DblCreditBase As Double, DblCreditOriginal As Double
                Dim DblPaidBase As Double, DblPaidOriginal As Double
                Dim DblBalanceBase As Double, DblBalanceOriginal As Double
                Dim DblAppliedBase As Double, DblAppliedOriginal As Double
                Dim StrPaidStatus As String

                DblReceiptBase = Val(cls00Regional.Nothing_toString(vDs02Sales.Tables(0).Rows(0)!ReceiptBase))
                DblReceiptOriginal = Val(cls00Regional.Nothing_toString(vDs02Sales.Tables(0).Rows(0)!ReceiptOriginal))
                DblCreditBase = Val(cls00Regional.Nothing_toString(vDs02Sales.Tables(0).Rows(0)!CreditBase))
                DblCreditOriginal = Val(cls00Regional.Nothing_toString(vDs02Sales.Tables(0).Rows(0)!CreditOriginal))

                DblPaidBase = DblReceiptBase + DblCreditBase
                DblPaidOriginal = DblReceiptOriginal + DblCreditOriginal

                DblBalanceBase = Val(cls00Regional.Nothing_toString(vDs02Sales.Tables(0).Rows(0)!ValueBase)) + Val(cls00Regional.Nothing_toString(vDs02Sales.Tables(0).Rows(0)!GSTBase)) - DblCreditBase - DblReceiptBase
                DblBalanceOriginal = Val(cls00Regional.Nothing_toString(vDs02Sales.Tables(0).Rows(0)!ValueOriginal)) + Val(cls00Regional.Nothing_toString(vDs02Sales.Tables(0).Rows(0)!GSTOriginal)) - DblCreditOriginal - DblReceiptOriginal

                DblAppliedBase = Val(cls00Regional.Nothing_toString(vDs02Sales.Tables(0).Rows(0)!ValueBase)) + Val(cls00Regional.Nothing_toString(vDs02Sales.Tables(0).Rows(0)!GSTBase))
                DblAppliedOriginal = Val(cls00Regional.Nothing_toString(vDs02Sales.Tables(0).Rows(0)!ValueOriginal)) + Val(cls00Regional.Nothing_toString(vDs02Sales.Tables(0).Rows(0)!GSTOriginal))

                If DblBalanceOriginal = 0 Then
                    StrPaidStatus = "Y"
                Else
                    StrPaidStatus = "N"
                End If

                Dim updateStr As String = " update m02Sales set WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', ReceiptBase=" & DblReceiptBase & ",ReceiptOriginal=" & DblReceiptOriginal & "," &
                                          "CreditBase=" & DblCreditBase & ",CreditOriginal=" & DblCreditOriginal & ",PaidBase=" & DblPaidBase & "," &
                                          "PaidOriginal=" & DblPaidOriginal & ",BalanceBase=" & DblBalanceBase & ",BalanceOriginal=" & DblBalanceOriginal & "," &
                                          "AppliedBase=" & DblAppliedBase & ",AppliedOriginal=" & DblAppliedOriginal & ",PaidStatus='" & StrPaidStatus & "' where code=" &
                                          cls00Regional.Nothing_toString(vDs02Sales.Tables(0).Rows(0)!code) & " "
                If cls00Connection.UpdateData(updateStr, vpConnStr) = False Then Throw New Exception(" update ARIN error! ")
            End If
            vDs02Sales.Clear()
            vDs02Sales.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    'finish
    Public Sub Sales_RecalculateHeader_Recv_Jrnv_ExGl(ByVal vVoucherNumber As String)
        Try
            Dim vSql As String
            'Recv Detail
            vSql = "UPDATE m02Sales SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', RecvExGl = (SELECT SUM(A.ValueBase+A.GstBase) FROM m02RecvDet A, m02Recv B WHERE " &
                "A.VoucherNumber=B.VoucherNumber AND A.SubCode = 'AREX' AND A.RefType = m02Sales.VoucherNumber AND " &
                "B.PostStatus = 'P' ) WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "' "
            If cls00Connection.UpdateData(vSql, vpConnStr) = False Then Throw New Exception(" update ARIN error! ")

            vSql = "UPDATE m02Sales SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', RecvExGl = 0 WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "' " &
                "AND RecvExGl IS NULL "
            If cls00Connection.UpdateData(vSql, vpConnStr) = False Then Throw New Exception(" update ARIN error! ")

        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    'finish
    Public Sub Sales_RecalculateHeader_Commission(ByVal vVoucherNumber As String)
        Try
            Dim vSql As String
            Dim ds As New DataSet, dsc As New DataSet
            'Recv Detail
            vSql = "SELECT * FROM M02SALES  WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "' "
            ds = cls00Connection.getDataSet(vSql)
            vSql = "SELECT * FROM M02SalesCommDetails  WHERE DocType='ARIN' AND  DocRef= '" & cls00Regional.String_Filter(vVoucherNumber) & "' "
            dsc = cls00Connection.getDataSet(vSql)

            For I = 0 To RowCount(dsc) - 1
                Dim COMMDUE As Double = 0
                Select Case Trim(UCase(GetDsValue(dsc, "METHOD", I)))
                    Case "FS"
                        COMMDUE = Val(GetDsValue(dsc, "CommAmt", I))
                    Case "PSV"
                        COMMDUE = Val(GetDsValue(dsc, "CommPCT", I)) / 100 * Val(GetDsValue(ds, "ValueBASE"))
                    Case "PGP"
                        COMMDUE = Val(GetDsValue(dsc, "CommPCT", I)) / 100 * (Val(GetDsValue(ds, "ValueBASE")) - Val(GetDsValue(ds, "COSTVALUE")))
                End Select
                vSql = "UPDATE M02SalesCommDetails SET CommDue = " & COMMDUE & ",SalesValue=" & Val(GetDsValue(ds, "ValueBase")) & ",CostValue=" & Val(GetDsValue(ds, "COSTVALUE")) & ",GrossProfit=" & (Val(GetDsValue(ds, "ValueBase")) - Val(GetDsValue(ds, "COSTVALUE"))) & ",ContactType='" & GetDsValue(ds, "ContactType") & "',CustCode='" & GetDsValue(ds, "CustCode") & "',CalendarPeriod='" & GetDsValue(ds, "CalendarPeriod") & "',InvoiceAMT=" & Val(GetDsValue(ds, "AppliedBase")) & " WHERE CODE = '" & GetDsValue(dsc, "CODE", I) & "' "
                cls00Connection.UpdateData(vSql)
            Next I

            dsc.Clear()
            dsc.Dispose()
            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    'finish
    Public Sub Sales_Header_Insert_Commission(ByVal vVoucherNumber As String)
        Try
            Dim vSql As String
            Dim ds As New DataSet, dsc As New DataSet
            'Recv Detail
            vSql = "SELECT * FROM M02SALES  WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "' "
            ds = cls00Connection.getDataSet(vSql)
            vSql = "SELECT * FROM M02SalesCommDetails  WHERE DocType='ARIN' AND  DocRef= '" & cls00Regional.String_Filter(vVoucherNumber) & "' "
            dsc = cls00Connection.getDataSet(vSql)
            If RowCount(dsc) > 0 Then Exit Sub

            dsc.Clear()

            dsc = cls00Connection.getDataSet("select * from M03CommSetup where ContactType='" & cls00Regional.String_Filter(GetDsValue(ds, "ContactType")) & "' and CustCode='" & cls00Regional.String_Filter(GetDsValue(ds, "CustCode")) & "'")

            If RowCount(dsc) > 0 Then
                For i = 0 To RowCount(dsc) - 1
                    Dim tempStr As String = "Insert into M02SalesCommDetails(DocType,DocRef,DocDate,status,StaffID,Method,CommPct,CommAmt,CommDue,SalesValue,CostValue,GrossProfit,Entrystaff,EntryDate,LastAddEditStaff,LastAddEditDate,ContactType,CustCode,CalendarPeriod,InvoiceAMT)Values(" &
                                                                 "'ARIN','" & cls00Regional.String_Filter(vVoucherNumber) & "',CONVERT(DATETIME,'" & GetDsValue(ds, "SALESDATE") & "',103),'O','" & cls00Regional.String_Filter(GetDsValue(dsc, "Staffid", i)) & "'," &
                                                                 "'" & cls00Regional.String_Filter(GetDsValue(dsc, "Method", i)) & "'," & Val(GetDsValue(dsc, "CommPct", i)) & "," & Val(GetDsValue(dsc, "CommAmt", i)) & ",0," & Val(GetDsValue(ds, "ValueBase")) & "," & Val(GetDsValue(ds, "COSTVALUE")) & "," & (Val(GetDsValue(ds, "ValueBase")) - Val(GetDsValue(ds, "COSTVALUE"))) & "," &
                                                                 "'" & vpStaffId & "',convert(datetime,'" & Now & "',103),'" & vpStaffId & "',convert(datetime,'" & Now & "',103),'" & GetDsValue(ds, "ContactType") & "','" & GetDsValue(ds, "CustCode") & "','" & GetDsValue(ds, "CalendarPeriod") & "'," & Val(GetDsValue(ds, "AppliedBase")) & ")"
                    Dim insertStr As String = ""
                    If GetDsValue(dsc, "EffectDateFrom", i) = "" Then
                        If GetDsValue(dsc, "EffectDateTo", i) = "" Then
                            'if neither effectdateto or from has value
                            insertStr = tempStr
                        Else
                            'if effectdateto is not null and effectdatefrom is null
                            If CDate(GetDsValue(ds, "SalesDate")) <= CDate(GetDsValue(dsc, "EffectDateTo", i)) Then
                                insertStr = tempStr
                            End If
                        End If
                    Else
                        'if EffectDateFrom has value
                        If GetDsValue(dsc, "EffectDateTo", i) = "" Then
                            'if from has value and to has none
                            If CDate(GetDsValue(ds, "SalesDate")) >= CDate(GetDsValue(dsc, "EffectDateFrom", i)) Then
                                insertStr = tempStr
                            End If
                        Else

                            'if effectdateto is not null and effectdatefrom is not null
                            If CDate(GetDsValue(ds, "SalesDate")) <= CDate(GetDsValue(dsc, "EffectDateTo", i)) And CDate(GetDsValue(ds, "SalesDate")) >= CDate(GetDsValue(dsc, "EffectDateFrom", i)) Then
                                insertStr = tempStr
                            End If
                        End If
                    End If

                    If insertStr <> "" Then
                        If cls00Connection.UpdateData(insertStr) = False Then Throw New Exception("Insert Commssion error!")
                    End If
                Next i
            End If

            dsc.Clear()
            dsc.Dispose()
            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub Sales_PeriodProcess_By_CalPeriod(ByVal pPeriod As String)
        Try
            If pPeriod = "" Then Exit Sub
            Dim DicPara As New Dictionary(Of String, Object), EffectCount As Integer = 0
            DicPara.Add("VarChar#@AsPerPeriod", pPeriod)
            EffectCount = cls00SPF.ExecuteProcCount("sp02_SalesPeriodProcess_CalPeriod", DicPara, vpConnStr)
        Catch ex As Exception
            MsgBox("<z02Sales.Sales_PeriodProcess_By_CalPeriod> " & ex.Message)
        End Try
    End Sub

    Public Sub Sales_PeriodProcess_By_CalPeriod(ByVal pPeriod As String, ByVal pPeriodFrom As String)
        Dim strSql As String = ""
        Dim strCounter As Integer, strCounterYr As Integer
        Dim strBeginYr As String = "", strCurrentYr As String = ""

        strBeginYr = pPeriodFrom
        strCurrentYr = pPeriod

        strCounter = Right(pPeriodFrom, 2)
        strCounterYr = Left(pPeriodFrom, 4)

        Do While strCounterYr <= Left(pPeriod, 4)
            Do While strCounter <= 12
                ' Check strBeginYr is not greater than pPeriod
                If strBeginYr <= pPeriod Then
                    ' Receipt Detail
                    strSql = "UPDATE m02Sales " &
                        "SET PeriodPaid = (SELECT SUM(Isnull(A.ValueBase,0)) + SUM(isnull(A.GstBase,0)) FROM m02RecvDet A, m02Recv B WHERE " &
                        "A.VoucherNumber=B.VoucherNumber AND A.SubCode = 'ARIN' AND A.RefType = m02Sales.VoucherNumber AND " &
                        "B.PostStatus = 'P' AND B.CalendarPeriod <= '" & pPeriod & "') WHERE CalendarPeriod = '" & cls00Regional.String_Filter(strBeginYr) & "' "
                    cls00Connection.UpdateData(strSql, vpConnStr)

                    strSql = "UPDATE m02Sales " &
                        "SET OPeriodPaid = (SELECT SUM(Isnull(A.ValueOriginal,0)) + SUM(Isnull(A.GstOriginal,0)) FROM m02RecvDet A, m02Recv B WHERE " &
                        "A.VoucherNumber=B.VoucherNumber AND A.SubCode = 'ARIN' AND A.RefType = m02Sales.VoucherNumber AND " &
                        "B.PostStatus = 'P' AND B.CalendarPeriod <= '" & pPeriod & "') WHERE CalendarPeriod = '" & cls00Regional.String_Filter(strBeginYr) & "' "
                    cls00Connection.UpdateData(strSql, vpConnStr)

                    ' Journal Detail
                    strSql = "UPDATE m02Sales " &
                        "SET PeriodCredit = (SELECT SUM(Isnull(A.CreditBase,0))-SUM(Isnull(A.DebitBase,0)) FROM m02JrnvDet A, m02Jrnv B WHERE " &
                        "A.VoucherNumber=B.VoucherNumber AND A.Sub = 'ARIN' AND A.RefType = m02Sales.VoucherNumber AND " &
                        "B.PostStatus = 'P' AND B.CalendarPeriod <= '" & pPeriod & "') WHERE CalendarPeriod = '" & cls00Regional.String_Filter(strBeginYr) & "' "
                    cls00Connection.UpdateData(strSql, vpConnStr)

                    strSql = "UPDATE m02Sales " &
                        "SET OPeriodCredit = (SELECT SUM(Isnull(A.CreditOriginal,0))-SUM(Isnull(A.DebitOriginal,0)) FROM m02JrnvDet A, m02Jrnv B WHERE " &
                        "A.VoucherNumber=B.VoucherNumber AND A.Sub = 'ARIN' AND A.RefType = m02Sales.VoucherNumber AND " &
                        "B.PostStatus = 'P' AND B.CalendarPeriod <= '" & pPeriod & "') WHERE CalendarPeriod = '" & cls00Regional.String_Filter(strBeginYr) & "' "
                    cls00Connection.UpdateData(strSql, vpConnStr)

                    ' Null Receipt
                    strSql = "UPDATE m02Sales SET PeriodPaid = 0 WHERE PeriodPaid IS NULL AND CalendarPeriod = '" & cls00Regional.String_Filter(strBeginYr) & "' "
                    cls00Connection.UpdateData(strSql, vpConnStr)

                    strSql = "UPDATE m02Sales SET OPeriodPaid = 0 WHERE OPeriodPaid IS NULL AND CalendarPeriod = '" & cls00Regional.String_Filter(strBeginYr) & "' "
                    cls00Connection.UpdateData(strSql, vpConnStr)

                    ' Null Jrnv
                    strSql = "UPDATE m02Sales SET PeriodCredit = 0 WHERE PeriodCredit IS NULL AND CalendarPeriod = '" & cls00Regional.String_Filter(strBeginYr) & "' "
                    cls00Connection.UpdateData(strSql, vpConnStr)

                    strSql = "UPDATE m02Sales SET OPeriodCredit = 0 WHERE OPeriodCredit IS NULL AND CalendarPeriod = '" & cls00Regional.String_Filter(strBeginYr) & "' "
                    cls00Connection.UpdateData(strSql, vpConnStr)

                    ' Recal Period Bal
                    strSql = "UPDATE m02Sales SET PeriodBalance=ValueBase+GstBase-PeriodPaid-PeriodCredit WHERE CalendarPeriod = '" & cls00Regional.String_Filter(strBeginYr) & "' "
                    cls00Connection.UpdateData(strSql, vpConnStr)

                    strSql = "UPDATE m02Sales SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', OPeriodBalance=ValueOriginal+GstOriginal-OPeriodPaid-OPeriodCredit WHERE CalendarPeriod = '" & cls00Regional.String_Filter(strBeginYr) & "' "
                    cls00Connection.UpdateData(strSql, vpConnStr)

                    strCounter = strCounter + 1
                    If strCounter <= 12 Then
                        If strCounter < 10 Then
                            strBeginYr = Replace(Str(Int(strCounterYr)), " ", "") + Replace(Str(Int(strCounter)), " ", "0")
                        Else
                            strBeginYr = Replace(Str(Int(strCounterYr)), " ", "") + Replace(Str(Int(strCounter)), " ", "")
                        End If
                    End If
                Else
                    Exit Sub
                End If
            Loop ' Do While strCounter <= 12

            strCounterYr = strCounterYr + 1
            strCounter = 1
            If strCounter <= 12 Then
                If strCounter < 10 Then
                    strBeginYr = Replace(Str(Int(strCounterYr)), " ", "") + Replace(Str(Int(strCounter)), " ", "0")
                Else
                    strBeginYr = Replace(Str(Int(strCounterYr)), " ", "") + Replace(Str(Int(strCounter)), " ", "")
                End If
            End If
        Loop ' Do While strCounterYr <= Left(pPeriod, 4)   
    End Sub

    Public Sub Sales_PeriodProcess_By_CustCode_CalPeriod(ByVal pPeriod As String, ByVal pCustCode As String, ByVal pCalendarPeriod As String)
        Try
            Dim strsql As String, strSqlCustCode As String, strSqlCalendar As String

            strSqlCustCode = " AND CustCode = '" & cls00Regional.String_Filter(pCustCode) & "' "
            strSqlCalendar = " AND CalendarPeriod = '" & cls00Regional.String_Filter(pCalendarPeriod) & "' "

            ' Receipt Detail
            strsql = "UPDATE m02Sales " &
                "SET PeriodPaid = (SELECT SUM(A.ValueBase) + SUM(A.GstBase) FROM m02RecvDet A, m02Recv B WHERE " &
                "A.VoucherNumber=B.VoucherNumber AND A.SubCode = 'ARIN' AND A.RefType = m02Sales.VoucherNumber AND " &
                "B.PostStatus = 'P' AND B.CalendarPeriod <= '" & pPeriod & "') WHERE 1=1 " & strSqlCustCode & strSqlCalendar
            cls00Connection.UpdateData(strsql, vpConnStr)

            strsql = "UPDATE m02Sales " &
                "SET OPeriodPaid = (SELECT SUM(A.ValueOriginal) + SUM(A.GstOriginal) FROM m02RecvDet A, m02Recv B WHERE " &
                "A.VoucherNumber=B.VoucherNumber AND A.SubCode = 'ARIN' AND A.RefType = m02Sales.VoucherNumber AND " &
                "B.PostStatus = 'P' AND B.CalendarPeriod <= '" & pPeriod & "') WHERE 1=1 " & strSqlCustCode & strSqlCalendar
            cls00Connection.UpdateData(strsql, vpConnStr)

            ' Journal Detail
            strsql = "UPDATE m02Sales " &
                "SET PeriodCredit = (SELECT SUM(A.CreditBase)-SUM(A.DebitBase) FROM m02JrnvDet A, m02Jrnv B WHERE " &
                "A.VoucherNumber=B.VoucherNumber AND A.Sub = 'ARIN' AND A.RefType = m02Sales.VoucherNumber AND " &
                "B.PostStatus = 'P' AND B.CalendarPeriod <= '" & pPeriod & "') WHERE 1=1 " & strSqlCustCode & strSqlCalendar
            cls00Connection.UpdateData(strsql, vpConnStr)

            strsql = "UPDATE m02Sales " &
                "SET OPeriodCredit = (SELECT SUM(A.CreditOriginal)-SUM(A.DebitOriginal) FROM m02JrnvDet A, m02Jrnv B WHERE " &
                "A.VoucherNumber=B.VoucherNumber AND A.Sub = 'ARIN' AND A.RefType = m02Sales.VoucherNumber AND " &
                "B.PostStatus = 'P' AND B.CalendarPeriod <= '" & pPeriod & "') WHERE 1=1 " & strSqlCustCode & strSqlCalendar
            cls00Connection.UpdateData(strsql, vpConnStr)

            ' Null Receipt
            strsql = "UPDATE m02Sales SET PeriodPaid = 0 WHERE PeriodPaid IS NULL " & strSqlCustCode & strSqlCalendar
            cls00Connection.UpdateData(strsql, vpConnStr)

            strsql = "UPDATE m02Sales SET OPeriodPaid = 0 WHERE OPeriodPaid IS NULL " & strSqlCustCode & strSqlCalendar
            cls00Connection.UpdateData(strsql, vpConnStr)

            ' Null Jrnv
            strsql = "UPDATE m02Sales SET PeriodCredit = 0 WHERE PeriodCredit IS NULL " & strSqlCustCode & strSqlCalendar
            cls00Connection.UpdateData(strsql, vpConnStr)

            strsql = "UPDATE m02Sales SET OPeriodCredit = 0 WHERE OPeriodCredit IS NULL " & strSqlCustCode & strSqlCalendar
            cls00Connection.UpdateData(strsql, vpConnStr)

            ' Recal Period Bal
            strsql = "UPDATE m02Sales SET PeriodBalance=ValueBase+GstBase-PeriodPaid-PeriodCredit WHERE 1=1 " & strSqlCustCode & strSqlCalendar
            cls00Connection.UpdateData(strsql, vpConnStr)

            strsql = "UPDATE m02Sales SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', OPeriodBalance=ValueOriginal+GstOriginal-OPeriodPaid-OPeriodCredit WHERE 1=1 " & strSqlCustCode & strSqlCalendar
            cls00Connection.UpdateData(strsql, vpConnStr)
        Catch ex As Exception
            MsgBox("<z02Sales.Sales_PeriodProcess_By_CustCode_CalPeriod> " & ex.Message)
        End Try
    End Sub

    Public Sub Sales_PeriodProcess(ByVal pPeriod As String, Optional ByVal pCustCode As String = "")
        Try
            Dim strSql As String = ""

            ' Receipt Detail
            strSql = "UPDATE m02Sales SET PeriodPaid = (SELECT SUM(A.ValueBase) + SUM(A.GstBase) " _
                & "FROM m02RecvDet A, m02Recv B WHERE A.VoucherNumber=B.VoucherNumber AND A.SubCode = 'ARIN' " _
                & "AND A.RefType = m02Sales.VoucherNumber AND B.PostStatus = 'P' AND B.CalendarPeriod <= '" & pPeriod & "') "

            If pCustCode <> "" Then strSql = strSql & " WHERE CustCode LIKE '" & cls00Regional.String_Filter(Trim$(pCustCode)) & "%' "
            cls00Connection.UpdateData(strSql, vpConnStr)

            strSql = "UPDATE m02Sales " &
                "SET OPeriodPaid = (SELECT SUM(A.ValueOriginal) + SUM(A.GstOriginal) FROM m02RecvDet A, m02Recv B WHERE " &
                "A.VoucherNumber=B.VoucherNumber AND A.SubCode = 'ARIN' AND A.RefType = m02Sales.VoucherNumber AND " &
                "B.PostStatus = 'P' AND B.CalendarPeriod <= '" & pPeriod & "') "

            If pCustCode <> "" Then strSql = strSql & " WHERE CustCode LIKE '" & cls00Regional.String_Filter(Trim$(pCustCode)) & "%' "
            cls00Connection.UpdateData(strSql, vpConnStr)

            ' Journal Detail
            strSql = "UPDATE m02Sales " &
                "SET PeriodCredit = (SELECT SUM(A.CreditBase)-SUM(A.DebitBase) FROM m02JrnvDet A, m02Jrnv B WHERE " &
                "A.VoucherNumber=B.VoucherNumber AND A.Sub = 'ARIN' AND A.RefType = m02Sales.VoucherNumber AND " &
                "B.PostStatus = 'P' AND B.CalendarPeriod <= '" & pPeriod & "') "
            If pCustCode <> "" Then strSql = strSql & " WHERE CustCode LIKE '" & cls00Regional.String_Filter(Trim$(pCustCode)) & "%' "
            cls00Connection.UpdateData(strSql, vpConnStr)

            strSql = "UPDATE m02Sales " &
                "SET OPeriodCredit = (SELECT SUM(A.CreditOriginal)-SUM(A.DebitOriginal) FROM m02JrnvDet A, m02Jrnv B WHERE " &
                "A.VoucherNumber=B.VoucherNumber AND A.Sub = 'ARIN' AND A.RefType = m02Sales.VoucherNumber AND " &
                "B.PostStatus = 'P' AND B.CalendarPeriod <= '" & pPeriod & "') "
            If pCustCode <> "" Then strSql = strSql & " WHERE CustCode LIKE '" & cls00Regional.String_Filter(Trim$(pCustCode)) & "%' "
            cls00Connection.UpdateData(strSql, vpConnStr)

            ' Null Receipt
            strSql = "UPDATE m02Sales SET PeriodPaid = 0 WHERE PeriodPaid IS NULL "
            If pCustCode <> "" Then strSql = strSql & " AND CustCode LIKE '" & cls00Regional.String_Filter(Trim$(pCustCode)) & "%' "
            cls00Connection.UpdateData(strSql, vpConnStr)

            strSql = "UPDATE m02Sales SET OPeriodPaid = 0 WHERE OPeriodPaid IS NULL "
            If pCustCode <> "" Then strSql = strSql & " AND CustCode LIKE '" & cls00Regional.String_Filter(Trim$(pCustCode)) & "%' "
            cls00Connection.UpdateData(strSql, vpConnStr)

            ' Null Jrnv
            strSql = "UPDATE m02Sales SET PeriodCredit = 0 WHERE PeriodCredit IS NULL "
            If pCustCode <> "" Then strSql = strSql & " AND CustCode LIKE '" & cls00Regional.String_Filter(Trim$(pCustCode)) & "%' "
            cls00Connection.UpdateData(strSql, vpConnStr)

            strSql = "UPDATE m02Sales SET OPeriodCredit = 0 WHERE OPeriodCredit IS NULL "
            If pCustCode <> "" Then strSql = strSql & " AND CustCode LIKE '" & cls00Regional.String_Filter(Trim$(pCustCode)) & "%' "
            cls00Connection.UpdateData(strSql, vpConnStr)

            ' Recal Period Bal
            strSql = "UPDATE m02Sales SET PeriodBalance=ValueBase+GstBase-PeriodPaid-PeriodCredit WHERE 1=1 "
            If pCustCode <> "" Then strSql = strSql & " AND CustCode LIKE '" & cls00Regional.String_Filter(Trim$(pCustCode)) & "%' "
            cls00Connection.UpdateData(strSql, vpConnStr)

            strSql = "UPDATE m02Sales SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', OPeriodBalance=ValueOriginal+GstOriginal-OPeriodPaid-OPeriodCredit WHERE 1=1 "
            If pCustCode <> "" Then strSql = strSql & " AND CustCode LIKE '" & cls00Regional.String_Filter(Trim$(pCustCode)) & "%' "
            cls00Connection.UpdateData(strSql, vpConnStr)
        Catch ex As Exception
            MsgBox("<z02Sales.Sales_PeriodProcess> " & ex.Message)
        End Try
    End Sub

    Public Sub Sales_PeriodProcess_Original(ByVal pPeriod As String, Optional ByVal pCustCode As String = "", Optional ByVal pCurrency As String = "")
        Dim strSql As String
        Dim StrCurrency As String = ""
        ' Receipt Detail
        If pCurrency <> "" Then
            StrCurrency = " and A.Currency='" & cls00Regional.String_Filter(pCurrency) & "' "
        Else
            StrCurrency = ""
        End If
        strSql = "UPDATE m02Sales " &
            "SET PeriodPaid = (SELECT SUM(A.ValueOriginal) + SUM(A.GstOriginal) FROM m02RecvDet A, m02Recv B WHERE " &
            "A.VoucherNumber=B.VoucherNumber AND A.SubCode = 'ARIN' AND A.RefType = m02Sales.VoucherNumber AND " &
            "B.PostStatus = 'P' AND B.CalendarPeriod <= '" & pPeriod & "'" & StrCurrency & ") "

        If pCustCode <> "" Then strSql = strSql & " WHERE CustCode LIKE '" & cls00Regional.String_Filter(Trim$(pCustCode)) & "%' "
        cls00Connection.UpdateData(strSql, vpConnStr)


        If pCurrency <> "" Then
            StrCurrency = " and A.Currency='" & cls00Regional.String_Filter(pCurrency) & "' "
        Else
            StrCurrency = ""
        End If
        ' Journal Detail
        strSql = "UPDATE m02Sales " &
            "SET PeriodCredit = (SELECT SUM(A.CreditOriginal)-SUM(A.DebitOriginal) FROM m02JrnvDet A, m02Jrnv B WHERE " &
            "A.VoucherNumber=B.VoucherNumber AND A.Sub = 'ARIN' AND A.RefType = m02Sales.VoucherNumber AND " &
            "B.PostStatus = 'P' AND B.CalendarPeriod <= '" & pPeriod & "'" & StrCurrency & ") "
        If pCustCode <> "" Then strSql = strSql & " WHERE CustCode LIKE '" & cls00Regional.String_Filter(Trim$(pCustCode)) & "%' "
        cls00Connection.UpdateData(strSql, vpConnStr)

        ' Null Receipt
        strSql = "UPDATE m02Sales SET PeriodPaid = 0 WHERE PeriodPaid IS NULL"
        If pCustCode <> "" Then strSql = strSql & " AND CustCode LIKE '" & cls00Regional.String_Filter(Trim$(pCustCode)) & "%' "
        cls00Connection.UpdateData(strSql, vpConnStr)

        ' Null Jrnv

        strSql = "UPDATE m02Sales SET PeriodCredit = 0 WHERE PeriodCredit IS NULL"
        If pCustCode <> "" Then strSql = strSql & " AND CustCode LIKE '" & cls00Regional.String_Filter(Trim$(pCustCode)) & "%' "
        cls00Connection.UpdateData(strSql, vpConnStr)

        ' Recal Period Bal
        strSql = "UPDATE m02Sales SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', PeriodBalance=ValueOriginal+GstOriginal-PeriodPaid-PeriodCredit WHERE 1=1 "
        If pCustCode <> "" Then strSql = strSql & " AND CustCode LIKE '" & cls00Regional.String_Filter(Trim$(pCustCode)) & "%' "
        cls00Connection.UpdateData(strSql, vpConnStr)

    End Sub

    Public Sub m02AR29_PeriodProcess(ByVal pContactType As String, ByVal pCustCode As String,
      ByVal pCalPeriod As String, Optional ByVal pMonthType As Integer = 0, Optional ByVal pCalPeriod2 As String = "", Optional ByVal pYear As String = "", Optional ByVal pCNAsReceipt As Boolean = True)

        If pCalPeriod2 <= pCalPeriod Then pCalPeriod2 = pCalPeriod

        Try
            Dim strSqlRear As String, strSql As String
            strSqlRear = "WHERE ContactType LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " _
                 & "AND CustCode = '" & cls00Regional.String_Filter(pCustCode) & "' "

            ' Clear
            cls00Connection.UpdateData("DELETE FROM m02AR29 " & strSqlRear, vpConnStr)

            ' Insert Sales <= the Period 
            cls00Connection.UpdateData("INSERT INTO m02AR29(VoucherDate,Type,VoucherNumber,DebitO,CreditO,BalanceO,DebitBaseO,CreditBaseO,BalanceBaseO," &
                "ContactType,CustCode,CalPeriod,Comments,ReferenceYour,Currency) " &
                "SELECT SalesDate,DocType,VoucherNumber,ValueOriginal+GstOriginal,0,0,ValueBase+GstBase,0,0," &
                "ContactType,CustCode,CalendarPeriod,Comments,ReferenceYour,Currency " &
                "FROM m02Sales WHERE PostStatus='P' AND ContactType LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " &
                "AND CustCode LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " &
                "AND CalendarPeriod <= '" & pCalPeriod2 & "' " &
                "AND DocType <> 'RECV' AND DocType <> 'PAYV' AND DocType <> 'JRNV' ", vpConnStr)



            ' Insert Receipts Details <= the Period, Group By vouchernumber 
            cls00Connection.UpdateData("INSERT INTO m02AR29(VoucherDate,Type,VoucherNumber,DebitO,CreditO,BalanceO,DebitBaseO,CreditBaseO,BalanceBaseO," &
                "ContactType,CustCode,CalPeriod,Comments,ReferenceYour,Currency) " &
                "SELECT MAX(A.ReceiptDate),'RECV',A.VoucherNumber,0,SUM(B.AppliedOriginal),0,0,SUM(B.AppliedBase),0," &
                "MAX(A.ContactTypeAcc),MAX(A.CustomerCodeAcc),MAX(A.CalendarPeriod),MAX(A.Comments),MAX(A.Cheque),'" & vppCurrBase & "'  " &
                "FROM m02Recv A, m02RecvDet B WHERE A.VoucherNumber = B.VoucherNumber AND A.PostStatus='P' " &
                "AND A.ContactTypeAcc LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " &
                "AND A.CustomerCodeAcc LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " &
                "AND A.CalendarPeriod <= '" & pCalPeriod2 & "' " &
                "AND (B.SubCode = 'ARIN' OR B.SubCode = 'ARLD') " &
                "GROUP BY A.VoucherNumber ", vpConnStr)


            ' Insert Journal Details <= the Period, Group By vouchernumber 
            cls00Connection.UpdateData("INSERT INTO m02AR29(VoucherDate,Type,VoucherNumber,DebitO,CreditO,BalanceO,DebitBaseO,CreditBaseO,BalanceBaseO," &
                "ContactType,CustCode,CalPeriod,Comments,ReferenceYour,Currency) " &
                "SELECT MAX(A.JournalDate),'JRNV',MAX(A.VoucherNumber),0,SUM(B.CreditOriginal),0,0,SUM(B.CreditBase),0," &
                "MAX(B.ContactType),MAX(B.CustCode),MAX(CalendarPeriod),MAX(A.Comments),'','" & vppCurrBase & "'  " &
                "FROM m02Jrnv A, m02JrnvDet B WHERE A.VoucherNumber=B.VoucherNumber AND A.PostStatus='P' " &
                "AND B.ContactType LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " &
                "AND B.CustCode LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " &
                "AND A.CalendarPeriod <= '" & pCalPeriod2 & "' " &
                "AND (B.Sub = 'ARIN' OR B.Sub = 'ARLD') " &
                "GROUP BY A.VoucherNumber ", vpConnStr)

            ' Update -CreditO to DebitO, -DebitO to CreditO
            If pCNAsReceipt Then
                cls00Connection.UpdateData("Update m02AR29 SET CreditO = CreditO-DebitO,DebitO = 0 " & strSqlRear & " AND DebitO < 0 ", vpConnStr)
                cls00Connection.UpdateData("Update m02AR29 SET DebitO = DebitO-CreditO,CreditO = 0 " & strSqlRear & " AND CreditO < 0 ", vpConnStr)
                cls00Connection.UpdateData("Update m02AR29 SET CreditBaseO = CreditBaseO-DebitBaseO,DebitBaseO = 0 " & strSqlRear & " AND DebitBaseO < 0 ", vpConnStr)
                cls00Connection.UpdateData("Update m02AR29 SET DebitBaseO = DebitBaseO-CreditBaseO,CreditBaseO = 0 " & strSqlRear & " AND CreditBaseO < 0 ", vpConnStr)
            End If

            cls00Connection.UpdateData("DELETE FROM m02AR29 " & strSqlRear & " AND DEBITBaseO = 0 AND CreditBaseO = 0 ", vpConnStr)

            cls00Connection.UpdateData("DELETE FROM m02AR29 " & strSqlRear & " AND DEBITO = 0 AND CreditO = 0 ", vpConnStr)

            '' Update Type, Comments (Clear Comments if not ARCN)
            'cls00Connection.UpdateData("UPDATE m02AR29 SET Comments = '' " & strSqlRear & " AND Type NOT IN ('ARCN', 'ARDN')", vpConnStr)

            cls00Connection.UpdateData("UPDATE m02AR29 SET Type = 'SALES' " & strSqlRear & " AND (Type = 'ARIN' OR Type = 'ARSJ') ", vpConnStr)
            cls00Connection.UpdateData("UPDATE m02AR29 SET Type = 'CREDIT NOTE' " & strSqlRear & " AND Type = 'ARCN' ", vpConnStr)
            cls00Connection.UpdateData("UPDATE m02AR29 SET Type = 'DEBIT NOTE' " & strSqlRear & " AND Type = 'ARDN' ", vpConnStr)
            cls00Connection.UpdateData("UPDATE m02AR29 SET TYPE = 'RECEIPT' " & strSqlRear & " AND Type = 'RECV' ", vpConnStr)
            cls00Connection.UpdateData("UPDATE m02AR29 SET TYPE = 'JOURNAL' " & strSqlRear & " AND Type = 'JRNV' ", vpConnStr)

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
            cls00Connection.UpdateData("Update m02AR29 SET AccountDate = VoucherDate " & strSqlRear, vpConnStr)

            If pYear = "Y" Then
                Call m02AR29_GetAging_yearNew(pContactType, pCustCode, pCalPeriod2)
                Call m02AR29_BringFoward_year(pContactType, pCustCode, pCalPeriod)
            Else
                If pMonthType = 12 Then
                    Call m02AR29_GetAging_year(pContactType, pCustCode, pCalPeriod2)
                    Call m02AR29_BringFoward_year(pContactType, pCustCode, pCalPeriod)
                Else
                    Call m02AR29_GetAging(pContactType, pCustCode, pCalPeriod2)
                    Call m02AR29_BringFoward(pContactType, pCustCode, pCalPeriod)
                End If
            End If
            ' Get Opening Balance amt
            strPeriodB4 = Left(pCalPeriod, 4) & Format(Val(Right(pCalPeriod, 2)) - 1, "00")
            strSql = "SELECT BalanceO FROM m02AR29 " & strSqlRear & "AND CalPeriod <= '" & strPeriodB4 & "' "

            ds02Temp = cls00Connection.getDataSet(strSql, vpConnStr)
            If ds02Temp.Tables(0).Rows.Count > 0 Then
                dblBalance = Val(ds02Temp.Tables(0).Rows(0)!BalanceO & "")
            End If

            strSql = "SELECT * FROM m02AR29 " & strSqlRear & "AND CalPeriod >= '" & pCalPeriod & "' " _
                  & "AND CalPeriod <= '" & pCalPeriod2 & "' ORDER BY VoucherDate, Type "
            ds02AR29 = cls00Connection.getDataSet(strSql, vpConnStr)

            If ds02AR29.Tables(0).Rows.Count > 0 Then
                dt02AR29 = ds02AR29.Tables(0)
                For Each dr02AR29 In dt02AR29.Rows
                    dblBalance = dblBalance + Val(dr02AR29!DEBITO & "") - Val(dr02AR29!CreditO & "")
                    strSql = "UPDATE m02AR29 SET BalanceO = " & Val(dblBalance) & " " _
                          & "WHERE VoucherNumber = '" & cls00Regional.String_Filter(dr02AR29!VoucherNumber & "") & "' " _
                          & "AND Code = " & dr02AR29!Code & " "
                    cls00Connection.UpdateData(strSql, vpConnStr)
                Next
            End If

            ' Get Opening BalanceBase amt
            strPeriodB4Base = Left(pCalPeriod, 4) & Format(Val(Right(pCalPeriod, 2)) - 1, "00")
            strSql = "SELECT BalanceBaseO FROM m02AR29 " & strSqlRear & "AND CalPeriod <= '" & strPeriodB4Base & "' "

            ds02TempBase = cls00Connection.getDataSet(strSql, vpConnStr)
            If ds02TempBase.Tables(0).Rows.Count > 0 Then
                dblBalanceBase = Val(ds02TempBase.Tables(0).Rows(0)!BalanceBaseO & "")
            End If

            strSql = "SELECT * FROM m02AR29 " & strSqlRear & "AND CalPeriod >= '" & pCalPeriod & "' " _
                  & "AND CalPeriod <= '" & pCalPeriod2 & "' ORDER BY VoucherDate, Type "
            ds02AR29Base = cls00Connection.getDataSet(strSql, vpConnStr)

            If ds02AR29Base.Tables(0).Rows.Count > 0 Then
                dt02AR29Base = ds02AR29Base.Tables(0)
                For Each dr02AR29Base In dt02AR29Base.Rows
                    dblBalanceBase = dblBalanceBase + Val(dr02AR29Base!DEBITBaseO & "") - Val(dr02AR29Base!CreditBaseO & "")
                    strSql = "UPDATE m02AR29 SET BalanceBaseO = " & Val(dblBalanceBase) _
                          & " WHERE VoucherNumber = '" & cls00Regional.String_Filter(dr02AR29Base!VoucherNumber & "") & "' " _
                          & "AND Code = " & dr02AR29Base!Code & " "
                    cls00Connection.UpdateData(strSql, vpConnStr)
                Next
            End If
        Catch ex As Exception
            MsgBox("<z02Sales.m02AR29_PeriodProcess> " & ex.Message)
        End Try
    End Sub

    Public Sub m02AR29_PeriodPayable(ByVal pContactType As String, ByVal pCustCode As String, ByVal pCalPeriod As String, Optional ByVal pCalPeriod2 As String = "")
        Try
            If pCalPeriod2 < pCalPeriod Then pCalPeriod2 = pCalPeriod

            Dim vSql As String
            vSql = "WHERE ContactType LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " &
                "   AND CustCode LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' "

            'Clear
            cls00Connection.UpdateData("DELETE FROM m02AR29 " & vSql)


            'Insert Sales <= the Period
            cls00Connection.UpdateData("INSERT INTO m02AR29(VoucherDate,Type,VoucherNumber,DebitO,CreditO,BalanceO," &
                "ContactType,CustCode,CalPeriod,Comments,ReferenceYour,Currency) " & _
 _
                "SELECT SalesDate,DocType,VoucherNumber,0,ValueOriginal+GstOriginal,0," &
                "ContactType,CustCode,CalendarPeriod,Comments,ReferenceYour,Currency " & _
 _
                "FROM m02Payable WHERE PostStatus='P' AND ContactType LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " &
                "AND CustCode LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " &
                "AND CalendarPeriod <= '" & pCalPeriod2 & "' " &
                "AND DocType <> 'RECV' AND DocType <> 'PAYV' AND DocType <> 'JRNV' ")


            'Insert Payments Details <= the Period, Group By vouchernumber
            cls00Connection.UpdateData("INSERT INTO m02AR29(VoucherDate,Type,VoucherNumber,DebitO,CreditO,BalanceO," &
                "ContactType,CustCode,CalPeriod,Comments,ReferenceYour,Currency) " & _
 _
                "SELECT MAX(A.PaymentDate),'PAYV',A.VoucherNumber,SUM(B.AppliedOriginal),0,0," &
                "MAX(A.ContactTypeAcc),MAX(A.CustomerCodeAcc),MAX(A.CalendarPeriod),'',MAX(A.Cheque),MAX(B.Currency) " & _
 _
                "FROM m02Payv A, m02PayvDet B WHERE A.VoucherNumber = B.VoucherNumber AND A.PostStatus='P' " &
                "AND A.ContactTypeAcc LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " &
                "AND A.CustomerCodeAcc LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " &
                "AND A.CalendarPeriod <= '" & pCalPeriod2 & "' " &
                "AND (B.SubCode = 'APIN' OR B.SubCode = 'APLD') " &
                "GROUP BY A.VoucherNumber ")


            'Insert Journal Details <= the Period, Group By vouchernumber
            cls00Connection.UpdateData("INSERT INTO m02AR29(VoucherDate,Type,VoucherNumber,DebitO,CreditO,BalanceO," &
                "ContactType,CustCode,CalPeriod,Comments,ReferenceYour,Currency) " & _
 _
                "SELECT MAX(A.JournalDate),'JRNV',MAX(A.VoucherNumber),SUM(B.DebitOriginal),SUM(B.CreditOriginal),0," &
                "MAX(B.ContactType),MAX(B.CustCode),MAX(CalendarPeriod),'','',MAX(B.Currency) " & _
 _
                "FROM m02Jrnv A, m02JrnvDet B WHERE A.VoucherNumber=B.VoucherNumber AND A.PostStatus='P' " &
                "AND B.ContactType LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " &
                "AND B.CustCode LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " &
                "AND A.CalendarPeriod <= '" & pCalPeriod2 & "' " &
                "AND (B.Sub = 'APIN' OR B.Sub = 'APLD') " &
                "GROUP BY A.VoucherNumber ")

            'Update -CreditO to DebitO, -DebitO to CreditO
            cls00Connection.UpdateData("Update m02AR29 SET CreditO = CreditO-DebitO,DebitO = 0 " & vSql & " AND DebitO < 0 ")
            cls00Connection.UpdateData("Update m02AR29 SET DebitO = DebitO-CreditO,CreditO = 0 " & vSql & " AND CreditO < 0 ")
            cls00Connection.UpdateData("DELETE FROM m02AR29 " & vSql & " AND DEBITO = 0 AND CreditO = 0 ")

            'Update Type, Comments (Clear Comments if not ARCN)
            cls00Connection.UpdateData("UPDATE m02AR29 SET Comments = '' " & vSql & " ")

            cls00Connection.UpdateData("UPDATE m02AR29 SET Type = 'PAYABLE' " & vSql & " AND (Type = 'APIN' OR Type = '') ")
            cls00Connection.UpdateData("UPDATE m02AR29 SET TYPE = 'PAYMENT' " & vSql & " AND Type = 'PAYV' ")
            cls00Connection.UpdateData("UPDATE m02AR29 SET TYPE = 'JOURNAL' " & vSql & " AND Type = 'JRNV' ")

            'Compute the BalanceO Based on Date,Type,Code
            cls00Connection.UpdateData("Update m02AR29 SET BalanceO = (SELECT SUM(DebitO-CreditO) FROM m02AR29 A " &
                    "WHERE A.ContactType=m02AR29.ContactType AND A.CustCode=m02AR29.CustCode AND " &
                    "(A.VoucherDate<m02AR29.VoucherDate OR " &
                    "(A.VoucherDate=m02AR29.VoucherDate AND A.Type<m02AR29.Type) OR " &
                    "(A.VoucherDate=m02AR29.VoucherDate AND A.Type=m02AR29.Type AND A.Code<=m02AR29.Code)))" & vSql)

            'Update Account Date Based On Sales Inv's SalesDate
            'Copy Over
            cls00Connection.UpdateData("Update m02AR29 SET AccountDate=VoucherDate " & vSql)

            Call m02AR29_Payable_GetAging(pContactType, pCustCode, pCalPeriod2)
            Call m02AR29_Payable_BringFoward(pContactType, pCustCode, pCalPeriod)

        Catch ex As Exception
            MsgBox("<z02Sales.m02AR29_PeriodPayable> " & ex.Message)
        End Try
    End Sub

    Public Sub m02AR29_PeriodPayableBase(ByVal pContactType As String, ByVal pCustCode As String, ByVal pCalPeriod As String, Optional ByVal pCalPeriod2 As String = "")
        Try
            If pCalPeriod2 < pCalPeriod Then pCalPeriod2 = pCalPeriod

            Dim vSql As String
            vSql = "WHERE ContactType LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " &
                "   AND CustCode LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' "

            'Clear
            cls00Connection.UpdateData("DELETE FROM m02AR29 " & vSql)


            'Insert Sales <= the Period
            cls00Connection.UpdateData("INSERT INTO m02AR29(VoucherDate,Type,VoucherNumber,DebitO,CreditO,BalanceO," &
                "ContactType,CustCode,CalPeriod,Comments,ReferenceYour,Currency) " & _
 _
                "SELECT SalesDate,DocType,VoucherNumber,0,ValueBase+GstBase,0," &
                "ContactType,CustCode,CalendarPeriod,Comments,ReferenceYour,'" & vppCurrBase & "' " & _
 _
                "FROM m02Payable WHERE PostStatus='P' AND ContactType LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " &
                "AND CustCode LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " &
                "AND CalendarPeriod <= '" & pCalPeriod2 & "' " &
                "AND DocType <> 'RECV' AND DocType <> 'PAYV' AND DocType <> 'JRNV' ")


            'Insert Payments Details <= the Period, Group By vouchernumber
            cls00Connection.UpdateData("INSERT INTO m02AR29(VoucherDate,Type,VoucherNumber,DebitO,CreditO,BalanceO," &
                "ContactType,CustCode,CalPeriod,Comments,ReferenceYour,Currency) " & _
 _
                "SELECT MAX(A.PaymentDate),'PAYV',A.VoucherNumber,SUM(B.AppliedBase),0,0," &
                "MAX(A.ContactTypeAcc),MAX(A.CustomerCodeAcc),MAX(A.CalendarPeriod),'',MAX(A.Cheque),'" & vppCurrBase & "' " & _
 _
                "FROM m02Payv A, m02PayvDet B WHERE A.VoucherNumber = B.VoucherNumber AND A.PostStatus='P' " &
                "AND A.ContactTypeAcc LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " &
                "AND A.CustomerCodeAcc LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " &
                "AND A.CalendarPeriod <= '" & pCalPeriod2 & "' " &
                "AND (B.SubCode = 'APIN' OR B.SubCode = 'APLD') " &
                "GROUP BY A.VoucherNumber ")


            'Insert Journal Details <= the Period, Group By vouchernumber
            cls00Connection.UpdateData("INSERT INTO m02AR29(VoucherDate,Type,VoucherNumber,DebitO,CreditO,BalanceO," &
                "ContactType,CustCode,CalPeriod,Comments,ReferenceYour,Currency) " & _
 _
                "SELECT MAX(A.JournalDate),'JRNV',MAX(A.VoucherNumber),SUM(B.DebitBase),SUM(B.CreditBase),0," &
                "MAX(B.ContactType),MAX(B.CustCode),MAX(CalendarPeriod),'','','" & vppCurrBase & "'  " & _
 _
                "FROM m02Jrnv A, m02JrnvDet B WHERE A.VoucherNumber=B.VoucherNumber AND A.PostStatus='P' " &
                "AND B.ContactType LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " &
                "AND B.CustCode LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " &
                "AND A.CalendarPeriod <= '" & pCalPeriod2 & "' " &
                "AND (B.Sub = 'APIN' OR B.Sub = 'APLD') " &
                "GROUP BY A.VoucherNumber ")

            'Update -CreditO to DebitO, -DebitO to CreditO
            cls00Connection.UpdateData("Update m02AR29 SET CreditO = CreditO-DebitO,DebitO = 0 " & vSql & " AND DebitO < 0 ")
            cls00Connection.UpdateData("Update m02AR29 SET DebitO = DebitO-CreditO,CreditO = 0 " & vSql & " AND CreditO < 0 ")
            cls00Connection.UpdateData("DELETE FROM m02AR29 " & vSql & " AND DEBITO = 0 AND CreditO = 0 ")

            'Update Type, Comments (Clear Comments if not ARCN)
            cls00Connection.UpdateData("UPDATE m02AR29 SET Comments = '' " & vSql & " ")

            cls00Connection.UpdateData("UPDATE m02AR29 SET Type = 'PAYABLE' " & vSql & " AND (Type = 'APIN' OR Type = '') ")
            cls00Connection.UpdateData("UPDATE m02AR29 SET TYPE = 'PAYMENT' " & vSql & " AND Type = 'PAYV' ")
            cls00Connection.UpdateData("UPDATE m02AR29 SET TYPE = 'JOURNAL' " & vSql & " AND Type = 'JRNV' ")

            'Compute the BalanceO Based on Date,Type,Code
            cls00Connection.UpdateData("Update m02AR29 SET BalanceO = (SELECT SUM(DebitO-CreditO) FROM m02AR29 A " &
                    "WHERE A.ContactType=m02AR29.ContactType AND A.CustCode=m02AR29.CustCode AND " &
                    "(A.VoucherDate<m02AR29.VoucherDate OR " &
                    "(A.VoucherDate=m02AR29.VoucherDate AND A.Type<m02AR29.Type) OR " &
                    "(A.VoucherDate=m02AR29.VoucherDate AND A.Type=m02AR29.Type AND A.Code<=m02AR29.Code)))" & vSql)

            'Update Account Date Based On Sales Inv's SalesDate
            'Copy Over
            cls00Connection.UpdateData("Update m02AR29 SET AccountDate=VoucherDate " & vSql)

            Call m02AR29_Payable_GetAging(pContactType, pCustCode, pCalPeriod2)
            Call m02AR29_Payable_BringFoward(pContactType, pCustCode, pCalPeriod)

        Catch ex As Exception
            MsgBox("<z02Sales.m02AR29_PeriodPayable> " & ex.Message)
        End Try
    End Sub

    Private Sub m02AR29_Payable_GetAging(ByVal pContactType As String, ByVal pCustCode As String, ByVal pCalPeriod As String)
        Try
            '1-30; 31-60; 61-90; 91-120; 121 +
            Dim pCredit As Double
            Dim pDebit30 As Double, pDebit60 As Double, pDebit90 As Double, pDebit120 As Double, pDebit121 As Double

            Dim vRsTemp As New DataSet, vSql As String
            vSql = " WHERE " &
                    "ContactType = '" & cls00Regional.String_Filter(pContactType) & "' AND " &
                    "CustCode = '" & cls00Regional.String_Filter(pCustCode) & "' AND " &
                    "CalPeriod <= '" & cls00Regional.String_Filter(pCalPeriod) & "' "

            'Credit
            vRsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) as A FROM m02AR29 " & vSql)

            If RowCount(vRsTemp) > 0 Then
                pCredit = Val(GetDsValue(vRsTemp, "A"))
            Else
                pCredit = 0
            End If

            vRsTemp.Clear()
            vRsTemp.Dispose()

            Dim LSendDate As String, LSdateDiff As String
            LSendDate = Format(DateAdd("d", -1, DateSerial(Val(Left(pCalPeriod, 4)), Val(Right(pCalPeriod, 2)) + 1, 1)), "dd/MM/yyyy")

            LSdateDiff = " DateDiff(""d"",VoucherDate, Convert(DateTime,'" & LSendDate & "',103)) "

            'Debit30
            vRsTemp = cls00Connection.getDataSet("SELECT SUM(CREDITO) as A FROM m02AR29 " & vSql & " AND " &
                                        LSdateDiff & " <= 30 ")

            If RowCount(vRsTemp) > 0 Then
                pDebit30 = Val(GetDsValue(vRsTemp, "A"))
            Else
                pDebit30 = 0
            End If

            vRsTemp.Clear()
            vRsTemp.Dispose()

            'Debit60
            vRsTemp = cls00Connection.getDataSet("SELECT SUM(CREDITO) as A FROM m02AR29 " & vSql & " AND " &
                                        LSdateDiff & " >  30 " & " AND " &
                                        LSdateDiff & " <= 60 ")

            If RowCount(vRsTemp) > 0 Then
                pDebit60 = Val(GetDsValue(vRsTemp, "A"))
            Else
                pDebit60 = 0
            End If

            vRsTemp.Clear()
            vRsTemp.Dispose()

            'Debit90
            vRsTemp = cls00Connection.getDataSet("SELECT SUM(CREDITO) as A FROM m02AR29 " & vSql & " AND " &
                                        LSdateDiff & " >  60 " & " AND " &
                                        LSdateDiff & " <= 90 ")

            If RowCount(vRsTemp) > 0 Then
                pDebit90 = Val(GetDsValue(vRsTemp, "A"))
            Else
                pDebit90 = 0
            End If

            'Debit120
            vRsTemp = cls00Connection.getDataSet("SELECT SUM(CREDITO) as A FROM m02AR29 " & vSql & " AND " &
                                        LSdateDiff & " >  90 " & " AND " &
                                        LSdateDiff & " <= 120 ")

            If RowCount(vRsTemp) > 0 Then
                pDebit120 = Val(GetDsValue(vRsTemp, "A"))
            Else
                pDebit120 = 0
            End If

            'Debit121
            vRsTemp = cls00Connection.getDataSet("SELECT SUM(CREDITO) as A FROM m02AR29 " & vSql & " AND " &
                                        LSdateDiff & " >  120 ")

            If RowCount(vRsTemp) > 0 Then
                pDebit121 = Val(GetDsValue(vRsTemp, "A"))
            Else
                pDebit121 = 0
            End If


            'Open Ledger method, Deduct from the earlier ones
            If pCredit <= pDebit121 Then
                pDebit121 = pDebit121 - pCredit
                pCredit = 0
            Else
                pCredit = pCredit - pDebit121
                pDebit121 = 0
            End If


            If pCredit <= pDebit120 Then
                pDebit120 = pDebit120 - pCredit
                pCredit = 0
            Else
                pCredit = pCredit - pDebit120
                pDebit120 = 0
            End If

            If pCredit <= pDebit90 Then
                pDebit90 = pDebit90 - pCredit
                pCredit = 0
            Else
                pCredit = pCredit - pDebit90
                pDebit90 = 0
            End If

            If pCredit <= pDebit60 Then
                pDebit60 = pDebit60 - pCredit
                pCredit = 0
            Else
                pCredit = pCredit - pDebit60
                pDebit60 = 0
            End If

            'Last Record
            pDebit30 = pDebit30 - pCredit
            pCredit = 0

            cls00Connection.UpdateData("UPDATE m02AR29 SET  Debit30 = -(" & pDebit30 &
                                                "),Debit60 = -" & pDebit60 &
                                                ",Debit90 = -" & pDebit90 &
                                                ",Debit120= -" & pDebit120 &
                                                ",Debit121= -" & pDebit121 & vSql)
        Catch ex As Exception
            MsgBox("<z02Sales.m02AR29_Payable_GetAging> " & ex.Message)
        End Try
    End Sub

    Private Sub m02AR29_Payable_BringFoward(ByVal pContactType As String, ByVal pCustCode As String, ByVal pCalPeriod As String)
        Try
            Dim vRsTemp As New DataSet, vSql As String, LNdebitO As Double, LNcreditO As Double, LSperiodB4 As String

            LSperiodB4 = Left(pCalPeriod, 4) & Format(Val(Right(pCalPeriod, 2)) - 1, "00")
            vSql = " WHERE " &
                    "ContactType = '" & cls00Regional.String_Filter(pContactType) & "' AND " &
                    "CustCode = '" & cls00Regional.String_Filter(pCustCode) & "' AND " &
                    "CalPeriod <= '" & cls00Regional.String_Filter(LSperiodB4) & "' "

            'Get the B / F value
            vRsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO-CREDITO) as A FROM m02AR29 " & vSql)

            If RowCount(vRsTemp) > 0 Then
                LNdebitO = Val(GetDsValue(vRsTemp, "A"))
            Else
                LNdebitO = 0
            End If

            If LNdebitO < 0 Then
                LNcreditO = Math.Abs(LNdebitO)
                LNdebitO = 0
            Else
                LNcreditO = 0
            End If

            If LNdebitO <> 0 Or LNcreditO <> 0 Then
                cls00Connection.UpdateData("INSERT INTO m02AR29(VoucherDate,Type,VoucherNumber,DebitO,CreditO,BalanceO," &
                    "ContactType,CustCode,CalPeriod,Comments,ReferenceYour,Currency," &
                    "Debit30,Debit60,Debit90,Debit120,Debit121) " & _
 _
                    "SELECT TOP 1 NULL,'','B / F'," & LNdebitO & "," & LNcreditO & "," & (LNdebitO - LNcreditO) & "," &
                    "'" & cls00Regional.String_Filter(pContactType) & "','" & cls00Regional.String_Filter(pCustCode) & "','','','',Currency," &
                    "Debit30,Debit60,Debit90,Debit120,Debit121 " & _
 _
                    "FROM m02AR29 " & vSql)
            End If

            'Delete the past records
            cls00Connection.UpdateData("DELETE FROM m02AR29 " & vSql & " AND VoucherDate IS NOT NULL ")
        Catch ex As Exception
            MsgBox("<z02Sales.m02AR29_Payable_BringFoward> " & ex.Message)
        End Try
    End Sub

    Private Sub m02AR29_GetAging_year(ByVal pContactType As String, ByVal pCustCode As String, ByVal pCalPeriod As String)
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

        ' Credit 
        dsTemp = cls00Connection.getDataSet("SELECT SUM(CREDITO) as A ,SUM(CREDITBASEO) as B FROM m02AR29 " & strSql, vpConnStr)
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
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBASEO) AS B FROM m02AR29 " _
            & strSql & " AND CALPERIOD='" & strCalPeriod30 & "' ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit30 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase30 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit30 = 0
            dblDebitBase30 = 0
        End If

        ' Debit60 
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBASEO) AS B FROM m02AR29 " _
            & strSql & " AND CALPERIOD='" & strCalPeriod60 & "' ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit60 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase60 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit60 = 0
            dblDebitBase60 = 0
        End If

        ' Debit90 
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBASEO) AS B FROM m02AR29 " _
            & strSql & " AND CALPERIOD='" & strCalPeriod90 & "' ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit90 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase90 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit90 = 0
            dblDebitBase90 = 0
        End If

        ' Debit120 
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBASEO) AS B FROM m02AR29 " _
            & strSql & " AND CALPERIOD='" & strCalPeriod120 & "' ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit120 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase120 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit120 = 0
            dblDebitBase120 = 0
        End If

        ' Debit150 
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBASEO) AS B FROM m02AR29 " _
            & strSql & " AND CALPERIOD='" & strCalPeriod150 & "' ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit150 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase150 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit150 = 0
            dblDebitBase150 = 0
        End If

        ' Debit180 
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBaseO) AS B FROM m02AR29 " _
            & strSql & " AND CALPERIOD='" & strCalPeriod180 & "' ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit180 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase180 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit180 = 0
            dblDebitBase180 = 0
        End If

        ' Debit210  
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBaseO) AS B FROM m02AR29 " _
            & strSql & " AND CALPERIOD='" & strCalPeriod210 & "' ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit210 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase210 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit210 = 0
            dblDebitBase210 = 0
        End If

        ' Debit240  
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBASEO) AS B FROM m02AR29 " _
            & strSql & " AND CALPERIOD='" & strCalPeriod240 & "' ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit240 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase240 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit240 = 0
            dblDebitBase240 = 0
        End If

        ' Debit270  
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBASEO) AS B FROM m02AR29 " _
            & strSql & " AND CALPERIOD='" & strCalPeriod270 & "' ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit270 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase270 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit270 = 0
            dblDebitBase270 = 0
        End If

        ' Debit300  
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBaseO) AS B FROM m02AR29 " _
            & strSql & " AND CALPERIOD='" & strCalPeriod300 & "' ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit300 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase300 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit300 = 0
            dblDebitBase300 = 0
        End If

        ' Debit330 
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBaseO) AS B FROM m02AR29 " _
            & strSql & " AND CALPERIOD='" & strCalPeriod330 & "' ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit330 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase330 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit330 = 0
            dblDebitBase330 = 0
        End If

        ' Debit360 
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBaseO) AS B FROM m02AR29 " _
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

        cls00Connection.UpdateData("UPDATE m02AR29 SET  Debit30  = " & dblDebit30 &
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

    Private Sub m02AR29_BringFoward_year(ByVal pContactType As String, ByVal pCustCode As String, ByVal pCalPeriod As String)
        Dim dsTemp As DataSet = Nothing
        Dim strSql As String, strPeriodB4 As String
        Dim dblDebitO As Double, dblCreditO As Double, dblDebitBaseO As Double, dblCreditBaseO As Double

        strPeriodB4 = Left(pCalPeriod, 4) & Format(Val(Right(pCalPeriod, 2)) - 1, "00")
        strSql = " WHERE " &
                "ContactType = '" & cls00Regional.String_Filter(pContactType) & "' AND " &
                "CustCode = '" & cls00Regional.String_Filter(pCustCode) & "' AND " &
                "CalPeriod <= '" & cls00Regional.String_Filter(strPeriodB4) & "' "

        ' Get the B/F value
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO-CREDITO) AS A,SUM(DEBITBaseO-CREDITBaseO) AS B " _
                                           & "FROM m02AR29 " & strSql, vpConnStr)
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
            cls00Connection.UpdateData("INSERT INTO m02AR29(VoucherDate,Type,VoucherNumber,DebitO,CreditO,BalanceO,DebitBaseO,CreditBaseO,BalanceBaseO," &
                "ContactType,CustCode,CalPeriod,Comments,ReferenceYour,Currency," &
                "Debit30,Debit60,Debit90,Debit120,Debit121,Debit150,Debit180,Debit210,Debit240,Debit270,Debit300,Debit330,Debit360," &
                "DebitBase30,DebitBase60,DebitBase90,DebitBase120,DebitBase121,DebitBase150,DebitBase180,DebitBase210,DebitBase240,DebitBase270,DebitBase300,DebitBase330,DebitBase360) " &
                "SELECT TOP 1 NULL,'','B / F'," & dblDebitO & "," & dblCreditO & "," & (dblDebitO - dblCreditO) & "," & dblDebitBaseO & "," & dblCreditBaseO & "," & (dblDebitBaseO - dblCreditBaseO) & "," &
                "'" & cls00Regional.String_Filter(pContactType) & "','" & cls00Regional.String_Filter(pCustCode) & "','','','',Currency," &
                "Debit30,Debit60,Debit90,Debit120,Debit121,Debit150,Debit180,Debit210,Debit240,Debit270,Debit300,Debit330,Debit360," &
                "DebitBase30,DebitBase60,DebitBase90,DebitBase120,DebitBase121,DebitBase150,DebitBase180,DebitBase210,DebitBase240,DebitBase270,DebitBase300,DebitBase330,DebitBase360 " &
                "FROM m02AR29 " & strSql, vpConnStr)
        End If

        ' Delete the past records
        cls00Connection.UpdateData("DELETE FROM m02AR29 " & strSql & " AND VoucherDate IS NOT NULL ", vpConnStr)
    End Sub

    Private Sub m02AR29_GetAging_yearNew(ByVal pContactType As String, ByVal pCustCode As String, ByVal pCalPeriod As String)
        ' 1-30; 31-60; 61-90; 91-120; 120-150; 150-180; 180-210; 210-240; 240-270; 270-300; 300-330; 330-360;
        Dim dblCredit As Double
        Dim dblDebit30 As Double, dblDebit60 As Double, dblDebit90 As Double, dblDebit120 As Double, dblDebit150 As Double
        Dim dblDebit180 As Double, dblDebit210 As Double, dblDebit240 As Double, dblDebit270 As Double, dblDebit300 As Double
        Dim dblDebit330 As Double, dblDebit360 As Double, dblDebit361 As Double

        Dim dblCreditBase As Double
        Dim dblDebitBase30 As Double, dblDebitBase60 As Double, dblDebitBase90 As Double, dblDebitBase120 As Double, dblDebitBase150 As Double
        Dim dblDebitBase180 As Double, dblDebitBase210 As Double, dblDebitBase240 As Double, dblDebitBase270 As Double, dblDebitBase300 As Double
        Dim dblDebitBase330 As Double, dblDebitBase360 As Double, dblDebitBase361 As Double

        Dim dsTemp As DataSet = Nothing, strSql As String
        strSql = " WHERE " &
                "ContactType = '" & cls00Regional.String_Filter(pContactType) & "' AND " &
                "CustCode = '" & cls00Regional.String_Filter(pCustCode) & "' AND " &
                "CalPeriod <= '" & cls00Regional.String_Filter(pCalPeriod) & "' "

        ' Credit 
        dsTemp = cls00Connection.getDataSet("SELECT SUM(CREDITO) as A ,SUM(CREDITBASEO) as B FROM m02AR29 " & strSql, vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblCredit = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblCreditBase = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblCredit = 0
            dblCreditBase = 0
        End If

        Dim LSendDate As String, LSdateDiff As String
        LSendDate = Format(DateAdd("d", -1, DateSerial(Val(Left(pCalPeriod, 4)), Val(Right(pCalPeriod, 2)) + 1, 1)), "dd/MM/yyyy")

        LSdateDiff = " DateDiff(""M"",VoucherDate, Convert(DateTime,'" & LSendDate & "',103)) "

        ' Debit30 
        'dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBASEO) AS B FROM m02AR29 " _
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO ) AS A,SUM(DEBITBASEO) AS B FROM m02AR29 " _
            & strSql & " AND " & LSdateDiff & " <1 ", vpConnStr)

        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit30 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase30 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit30 = 0
            dblDebitBase30 = 0
        End If

        ' Debit60 
        '  dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBASEO) AS B FROM m02AR29 " _
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBASEO) AS B FROM m02AR29 " _
            & strSql & " AND " & LSdateDiff & " >=  1 " & " AND " & LSdateDiff & " < 2 ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit60 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase60 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit60 = 0
            dblDebitBase60 = 0
        End If

        ' Debit90 
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBASEO) AS B FROM m02AR29 " _
            & strSql & " AND " & LSdateDiff & " >=  2 " & " AND " & LSdateDiff & " < 3 ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit90 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase90 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit90 = 0
            dblDebitBase90 = 0
        End If

        ' Debit120 
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBASEO) AS B FROM m02AR29 " _
            & strSql & " AND " & LSdateDiff & " >=  3 " & " AND " & LSdateDiff & " < 4 ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit120 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase120 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit120 = 0
            dblDebitBase120 = 0
        End If

        ' Debit150 
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBASEO) AS B FROM m02AR29 " _
            & strSql & " AND " & LSdateDiff & " >=  4 " & " AND " & LSdateDiff & " < 5 ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit150 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase150 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit150 = 0
            dblDebitBase150 = 0
        End If

        ' Debit180 
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBASEO) AS B FROM m02AR29 " _
            & strSql & " AND " & LSdateDiff & " >=  5 " & " AND " & LSdateDiff & " < 6 ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit180 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase180 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit180 = 0
            dblDebitBase180 = 0
        End If

        ' Debit210  
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBASEO) AS B FROM m02AR29 " _
            & strSql & " AND " & LSdateDiff & " >=  6 " & " AND " & LSdateDiff & " < 7 ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit210 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase210 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit210 = 0
            dblDebitBase210 = 0
        End If

        ' Debit240  
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBASEO) AS B FROM m02AR29 " _
            & strSql & " AND " & LSdateDiff & " >=  7 " & " AND " & LSdateDiff & " < 8 ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit240 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase240 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit240 = 0
            dblDebitBase240 = 0
        End If

        ' Debit270  
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBASEO) AS B FROM m02AR29 " _
            & strSql & " AND " & LSdateDiff & " >= 8 " & " AND " & LSdateDiff & " < 9 ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit270 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase270 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit270 = 0
            dblDebitBase270 = 0
        End If

        ' Debit300  
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBASEO) AS B FROM m02AR29 " _
            & strSql & " AND " & LSdateDiff & " >=  9 " & " AND " & LSdateDiff & " < 10 ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit300 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase300 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit300 = 0
            dblDebitBase300 = 0
        End If

        ' Debit330 
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBASEO) AS B FROM m02AR29 " _
            & strSql & " AND " & LSdateDiff & " >=  10 " & " AND " & LSdateDiff & " < 11 ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit330 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase330 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit330 = 0
            dblDebitBase330 = 0
        End If

        ' Debit360 
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBASEO) AS B FROM m02AR29 " _
            & strSql & " AND " & LSdateDiff & " >=  11 " & " AND " & LSdateDiff & " < 12 ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit360 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase360 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit360 = 0
            dblDebitBase360 = 0
        End If

        ' Debit121
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBASEO) AS B FROM m02AR29 " _
            & strSql & " AND " & LSdateDiff & " >= 12 ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit361 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase361 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit361 = 0
            dblDebitBase361 = 0
        End If

        ' Open Ledger method, Deduct from the earlier ones

        If dblCredit <= dblDebit361 Then
            dblDebit361 = dblDebit361 - dblCredit
            dblCredit = 0
        Else
            dblCredit = dblCredit - dblDebit361
            dblDebit361 = 0
        End If

        If dblCreditBase <= dblDebitBase361 Then
            dblDebitBase361 = dblDebitBase361 - dblCreditBase
            dblCreditBase = 0
        Else
            dblCreditBase = dblCreditBase - dblDebitBase361
            dblDebitBase361 = 0
        End If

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

        cls00Connection.UpdateData("UPDATE m02AR29 SET  Debit30  = " & dblDebit30 &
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
                                   ",DebitBase360 = " & dblDebitBase360 &
                                    ",DebitBase121 = " & dblDebitBase361 & strSql, vpConnStr)
    End Sub

    Private Sub m02AR29_GetAging(ByVal pContactType As String, ByVal pCustCode As String, ByVal pCalPeriod As String)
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


        ' Credit  
        dsTemp = cls00Connection.getDataSet("SELECT SUM(CREDITO) as A,SUM(CREDITBASEO) as B FROM m02AR29 " & vSql, vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblCredit = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblCreditBase = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblCredit = 0
            dblCreditBase = 0
        End If

        Dim LSendDate As String, LSdateDiff As String
        LSendDate = Format(DateAdd("d", -1, DateSerial(Val(Left(pCalPeriod, 4)), Val(Right(pCalPeriod, 2)) + 1, 1)), "dd/MM/yyyy")
        LSdateDiff = " DateDiff(""M"",VoucherDate, Convert(DateTime,'" & LSendDate & "',103)) "

        ' Debit30 
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBaseO) AS B FROM m02AR29 " _
            & vSql & " AND " & LSdateDiff & " <1 ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit30 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase30 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit30 = 0
            dblDebitBase30 = 0
        End If

        ' Debit60 
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBaseO) AS B FROM m02AR29 " _
            & vSql & " AND " & LSdateDiff & " >= 1 " & " AND " & LSdateDiff & " < 2 ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit60 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase60 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit60 = 0
            dblDebitBase60 = 0
        End If

        ' Debit90  
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBaseO) AS B FROM m02AR29 " _
            & vSql & " AND " & LSdateDiff & " >= 2 " & " AND " & LSdateDiff & " < 3 ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit90 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase90 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit90 = 0
            dblDebitBase90 = 0
        End If

        ' Debit120  
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBaseO) AS B FROM m02AR29 " _
            & vSql & " AND " & LSdateDiff & " >=3 " & " AND " & LSdateDiff & " < 4 ", vpConnStr)
        If dsTemp.Tables(0).Rows.Count > 0 Then
            dblDebit120 = Val(dsTemp.Tables(0).Rows(0)!A & "")
            dblDebitBase120 = Val(dsTemp.Tables(0).Rows(0)!B & "")
        Else
            dblDebit120 = 0
            dblDebitBase120 = 0
        End If

        ' Debit121
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO) AS A,SUM(DEBITBaseO) AS B FROM m02AR29 " _
            & vSql & " AND " & LSdateDiff & " >=4 ", vpConnStr)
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

        cls00Connection.UpdateData("UPDATE m02AR29 SET  Debit30 = " & dblDebit30 &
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

    Private Sub m02AR29_BringFoward(ByVal pContactType As String, ByVal pCustCode As String, ByVal pCalPeriod As String)
        Dim dsTemp As DataSet = Nothing, vSql As String, LNdebitO As Double, LNcreditO As Double, LNdebitBaseO As Double, LNcreditBaseO As Double, LSperiodB4 As String

        Try
            LSperiodB4 = Left(pCalPeriod, 4) & Format(Val(Right(pCalPeriod, 2)) - 1, "00")
            vSql = " WHERE " &
                    "ContactType = '" & cls00Regional.String_Filter(pContactType) & "' AND " &
                    "CustCode = '" & cls00Regional.String_Filter(pCustCode) & "' AND " &
                    "CalPeriod <= '" & cls00Regional.String_Filter(LSperiodB4) & "' "

            ' Get the B/F value
            dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO-CREDITO) AS A,SUM(DEBITBaseO-CREDITBaseO) AS B FROM m02AR29 " & vSql, vpConnStr)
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
                cls00Connection.UpdateData("INSERT INTO m02AR29(VoucherDate,Type,VoucherNumber,DebitO,CreditO,BalanceO,DebitBaseO,CreditBaseO,BalanceBaseO," &
                    "ContactType,CustCode,CalPeriod,Comments,ReferenceYour,Currency," &
                    "Debit30,Debit60,Debit90,Debit120,Debit121, " &
                    "DebitBase30,DebitBase60,DebitBase90,DebitBase120,DebitBase121) " &
                    "SELECT TOP 1 NULL,'','B / F'," & LNdebitO & "," & LNcreditO & "," & (LNdebitO - LNcreditO) & "," &
                    LNdebitBaseO & "," & LNcreditBaseO & "," & (LNdebitBaseO - LNcreditBaseO) & "," &
                    "'" & cls00Regional.String_Filter(pContactType) & "','" & cls00Regional.String_Filter(pCustCode) & "'," &
                    "'','','',Currency," &
                    "Debit30,Debit60,Debit90,Debit120,Debit121, " &
                    "DebitBase30,DebitBase60,DebitBase90,DebitBase120,DebitBase121 " &
                    "FROM m02AR29 " & vSql, vpConnStr)
            End If

            ' Delete the past records
            cls00Connection.getDataSet("DELETE FROM m02AR29 " & vSql & " AND VoucherDate IS NOT NULL ", vpConnStr)
        Catch ex As Exception
            MsgBox("<z02Sales.m02AR29_BringFoward> " & ex.Message)
        End Try
    End Sub

    Public Sub Print_ARIN(ByVal pVouchernumber As String, Optional ByVal pIsDirectPrint As Boolean = False)
        Try
            Dim strStatus As String = "", strReport As String
            strReport = "\02AR00.rpt"

            Dim ds As DataSet
            ds = cls00Connection.getDataSet("SELECT * FROM m02Sales WHERE VoucherNumber='" & cls00Regional.String_Filter(pVouchernumber) & "'")
            If RowCount(ds) <= 0 Then Exit Sub

            If GetDsValue(ds, "DocType") = "ARSJ" Then
                strReport = "\02ARSJ00.RPT"
            ElseIf GetDsValue(ds, "DocType") = "ARDC" Then
                strReport = "\02AR00_DC.RPT"
            End If

            ' Initialize Table Logon Info for crystal report
            If cls00Common.Report_Init(vpReportDocument, strReport) = False Then Exit Sub

            vpReportDocument.SetParameterValue("pVoucherNumber", pVouchernumber)
            vpReportDocument.SetParameterValue("pGstRegNos", vppGstRegNos)
            vpReportDocument.SetParameterValue("pCompanyRoc", vppCompanyRoc)

            If GetDsValue(ds, "PostStatus") = "V" Then
                strStatus = "V O I D !"
            End If

            vpReportDocument.SetParameterValue("pStatus", strStatus)
            vpReportDocument.SetParameterValue("pDollars", Trim$(cls00Regional.Num_String(Val(GetDsValue(ds, "AppliedOriginal")), 1)))

            ds.Clear()
            ds.Dispose()

            'If vppRptARINSize <> "" Then
            '    For Each PS As Drawing.Printing.PaperSize In vpPrintDocument.PrinterSettings.PaperSizes
            '        If PS.PaperName.ToUpper = vppRptARINSize.ToUpper Then
            '            vpReportDocument.PrintOptions.PaperSize = CrystalDecisions.Shared.PaperSize.PaperA4Small
            '        End If
            '    Next
            'End If
            If vppRptARINSize <> "" Then
                Dim oPS As New Drawing.Printing.PrinterSettings
                Dim docToPrint As New Drawing.Printing.PrintDocument
                docToPrint.PrinterSettings.PrinterName = oPS.PrinterName
                Dim rawKind As Integer
                For i = 0 To docToPrint.PrinterSettings.PaperSizes.Count - 1
                    If docToPrint.PrinterSettings.PaperSizes(i).PaperName.ToUpper = vppRptARINSize.ToUpper Then
                        'rawKind = CInt(docToPrint.PrinterSettings.PaperSizes(i).GetType().GetField("kind", Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic).GetValue(docToPrint.PrinterSettings.PaperSizes(i)))
                        'vpReportDocument.PrintOptions.PaperSize = CType(rawKind, CrystalDecisions.Shared.PaperSize)
                        vpReportDocument.PrintOptions.PaperSize = docToPrint.PrinterSettings.PaperSizes(i).RawKind
                        Exit For
                    End If
                Next
            End If

            If vppPrinterNameCustomerInvoice <> "" Then
                Dim printer As String = cls00Print.GetPrinter(vppPrinterNameCustomerInvoice)
                If printer = "" Then
                    MessageBox.Show("Error Printer Setting ")
                    Exit Sub
                End If
                vpReportDocument.PrintOptions.PrinterName = printer
            End If

            If vppRptARINPreview = "N" Or pIsDirectPrint Then
                vpReportDocument.PrintToPrinter(1, False, 0, 0)
                If Not pIsDirectPrint Then MsgBox("Print Successful")
            Else

                'Dim Printing As New F00REPORT
                'Printing.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source
                'Printing.ShowDialog() ' Print report in Crystal Report Viewer
                'vpReportDocument.Close()
                If vppRptARINSize <> "" Or vppPrinterNameCustomerInvoice <> "" Then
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
            Throw ex
        End Try
    End Sub

    Public Function GetSalesPrintCounter(ByVal pVoucherNumber As String) As String
        Dim LSsql As String, LRs02Sales As New DataSet
        LSsql = "SELECT PrintCounter FROM m02Sales WHERE VoucherNumber = '" & pVoucherNumber & "' "
        LRs02Sales = cls00Connection.getDataSet(LSsql)
        If RowCount(LRs02Sales) > 0 Then
            GetSalesPrintCounter = GetDsValue(LRs02Sales, "PrintCounter")
        Else
            GetSalesPrintCounter = 0
        End If
        LRs02Sales.Clear()
        LRs02Sales.Dispose()
    End Function
    Public Sub Print_Sales(ByVal pVouchernumber As String)
        Print_Sales(pVouchernumber, False)
    End Sub
    Public Sub Print_Sales(ByVal pVouchernumber As String, pSimplex As Boolean)
        Try
            Dim strStatus As String = "", strReport As String
            strReport = "\02AR00.rpt"

            Dim ds As DataSet
            ds = cls00Connection.getDataSet("SELECT * FROM m02Sales WHERE VoucherNumber='" & cls00Regional.String_Filter(pVouchernumber) & "' And PostStatus<>'V'")
            If RowCount(ds) <= 0 Then Exit Sub

            ' Initialize Table Logon Info for crystal report
            Call cls00Common.Report_Init(vpReportDocument, strReport, pSimplex)

            vpReportDocument.SetParameterValue("pVoucherNumber", pVouchernumber)
            vpReportDocument.SetParameterValue("pGstRegNos", vppGstRegNos)
            vpReportDocument.SetParameterValue("pCompanyRoc", vppCompanyRoc)

            If GetDsValue(ds, "PostStatus") = "V" Then
                strStatus = "V O I D !"
            End If

            vpReportDocument.SetParameterValue("pStatus", strStatus)
            vpReportDocument.SetParameterValue("pDollars", Trim$(cls00Regional.Num_String(Val(GetDsValue(ds, "AppliedOriginal")), 1)))

            ds.Clear()
            ds.Dispose()

            'Dim Printing As New F00REPORT
            'Printing.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source
            vpReportDocument.PrintToPrinter(1, False, 0, 0)
            'Printing.ShowDialog() ' Print report in Crystal Report Viewer

            vpReportDocument.Close()
        Catch ex As Exception
            MsgBox("<f02Sales.Print_ARIN> " & ex.Message)
        End Try
    End Sub

    Public Function pSalesHeader_InsertRecords_ForDiscountNotes(ByVal vVoucherNumber As String,
                                                                                            ByVal vCalendarPeriod As String,
                                                                                            ByVal vDocType As String,
                                                                                            ByVal vDocPrefix As String,
                                                                                            ByVal vSalesDate As Date,
                                                                                            ByVal vDueDate As Date,
                                                                                            ByVal vContactType As String,
                                                                                            ByVal vCustCode As String,
                                                                                            ByVal vCustName As String,
                                                                                            ByVal vTerms As String,
                                                                                            ByVal vTermsDay As Double,
                                                                                            ByVal vCustBranchCode As String,
                                                                                            ByVal vCustAttention As String,
                                                                                            ByVal vReferenceYour As String,
                                                                                            ByVal vReferenceOUR As String,
                                                                                            ByVal vPoNo As String,
                                                                                            ByVal vCurrency As String,
                                                                                            ByVal vExchangeRate As Double,
                                                                                            ByVal vCustContactCode As String,
                                                                                            ByVal vComments As String,
                                                                                            ByVal vStaffCode As String,
                                                                                            ByVal vSupportCode As String,
                                                                                            ByVal vProspectID As String,
                                                                                            ByVal vProject As String,
                                                                                            ByVal vLedgerCode As String,
                                                                                            ByVal vSubLedgerCode As String,
                                                                                            ByVal vGST As String,
                                                                                            ByVal vGstRate As Double,
                                                                                            ByVal vSequenceJump As String,
                                                                                            ByVal vValueOriginal As Double,
                                                                                            ByVal vValueBase As Double,
                                                                                            ByVal vGstOriginal As Double,
                                                                                            ByVal vGstBase As Double,
                                                                                            ByVal vappliedOriginal As Double,
                                                                                            ByVal vappliedbase As Double,
                                                                                            ByVal vReceiptOriginal As Double,
                                                                                            ByVal vReceiptBase As Double,
                                                                                            ByVal vCreditOriginal As Double,
                                                                                            ByVal vCreditBase As Double,
                                                                                            ByVal vBalanceOriginal As Double,
                                                                                            ByVal vBalanceBase As Double,
                                                                                            ByVal vlblledgername As String,
                                                                                            ByVal vSTAFFID As String,
                                                                                            ByVal vENTRYDATE As Date,
                                                                                            ByVal vGlPeriod As String,
                                                                                            ByVal vPaidStatus As String,
                                                                                            ByVal vSalesGrp As String,
                                                                                            ByVal vCompanyGroup As String,
                                                                                            ByVal vLocateGrp As String,
                                                                                            ByVal vGstInclusive As Boolean,
                                                                                            ByVal vSystemPrefix As Boolean,
                                                                                            ByVal vPurpose As String,
                                                                                            ByVal vDepartment As String,
                                                                                            ByVal vPaidOriginal As Double,
                                                                                            ByVal vPaidBase As Double,
                                                                                            ByVal vSequenceMax As Double,
                                                                                            ByVal vAutoPost As Boolean,
                                                                                            ByVal vVehNo As String,
                                                                                            ByVal vDealer As String,
                                                                                            ByVal vDriver As String,
                                                                                            ByVal vDefaultAddress As String,
                                                                                            ByVal vCustAddBlock As String,
                                                                                            ByVal vCustAddNos As String,
                                                                                            ByVal vCustAddFloor As String,
                                                                                            ByVal vCustAddUnit As String,
                                                                                            ByVal vCustAddBuilding As String,
                                                                                            ByVal vCustAddress1 As String,
                                                                                            ByVal vCustAddStreet As String,
                                                                                            ByVal vCustAddPostal As String,
                                                                                            ByVal vCustAddState As String,
                                                                                            ByVal vCustAddCity As String,
                                                                                            ByVal vCustAddCountry As String,
                                                                                            ByVal vCustTelephone As String,
                                                                                            ByVal vDeliveryAddress1 As String,
                                                                                            ByVal vDeliveryAddress2 As String,
                                                                                            ByVal vCustFax As String,
                                                                                            ByVal vPrintCounter As String,
                                                                                            ByVal vSource As String,
                                                                                            ByVal vSourceRef As String,
                                                                                            ByVal vSourceSQLID As String,
                                                                                            ByVal vLocation As String,
                                                                                            ByVal vcode As String) As Boolean
        pSalesHeader_InsertRecords_ForDiscountNotes = False

        Dim strSql As String = "UPDATE m02Sales set " &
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
                                    " TermsDay=@setTermsDay , " &
                                    " CustBranchCode=@txtCustBranchCode , " &
                                    " CustAttention=@txtCustAttention , " &
                                    " ReferenceYour =@txtReferenceYour, " &
                                    " ReferenceOUR =@txtReferenceOUR, " &
                                    " PoNo = @txtPoNo, " &
                                    " Currency=@txtCurrency , " &
                                    " ExchangeRate = @txtExchangeRate, " &
                                    " CustContactCode=@txtCustContactCode , " &
                                    " Comments =@txtComments, " &
                                    " StaffCode= @txtStaffCode , " &
                                    " SupportCode= @txtSupportCode , " &
                                    " ProspectID=@txtProspectID , " &
                                    " Project=@txtProject , " &
                                    " LedgerCode = @txtLedgerCode, " &
                                    " SubLedgerCode =@txtSubLedgerCode, " &
                                    " GST= @txtGST , " &
                                    " GSTRate= @txtGSTRATE , " &
                                    " SequenceJump=@txtSequenceJump , " &
                                    " ValueOriginal =@txtValueOriginal, " &
                                    " ValueBase = @txtValueBase, " &
                                    " GstOriginal= @txtGstOriginal , " &
                                    " GstBase =@txtGstBase, " &
                                    " appliedOriginal= @txtappliedOriginal , " &
                                    " appliedbase =@txtappliedbase, " &
                                    " ReceiptOriginal =@txtReceiptOriginal, " &
                                    " ReceiptBase= @txtReceiptBase , " &
                                    " CreditOriginal =@txtCreditOriginal, " &
                                    " CreditBase= @txtCreditBase , " &
                                    " BalanceOriginal=@txtBalanceOriginal , " &
                                    " BalanceBase =@txtBalanceBase, " &
                                    " LEDGERNAME =@lblledgername,  " &
                                    " STAFFID=@txtSTAFFID , " &
                                    " ENTRYDATE= @txtENTRYDATE , " &
                                    " GlPeriod =@txtGlPeriod, " &
                                    " SalesGrp =@txtSalesGrp, " &
                                    " CompanyGroup =@txtCompanyGroup, " &
                                    " LocateGrp =@txtLocateGrp, " &
                                    " PaidStatus =@setPaidStatus , " &
                                    " GstInclusive= @setGstInclusive , " &
                                    " SystemPrefix= @SetSystemPrefix, " &
                                    " Purpose =@setPurpose  , " &
                                    " Department=@setDepartment   ,  " &
                                    " PaidOriginal =@setPaidOriginal  , " &
                                    " PaidBase=@setPaidBase   , " &
                                    " SequenceMax =@setSequenceMax  ,  " &
                                    " AutoPost =@setAutoPost , " &
                                    " VehNo =@setVehNo  , " &
                                    " Dealer=@setDealer   , " &
                                    " Driver=@setDriver  , " &
                                    " CustAddBlock=@setCustAddBlock  , " &
                                    " CustAddNos=@setCustAddNos , " &
                                    " CustAddFloor=@setCustAddFloor  , " &
                                    " CustAddUnit=@setCustAddUnit    , " &
                                    " CustAddBuilding=@setCustAddBuilding   , " &
                                    " CustAddress1= @setCustAddress1   , " &
                                    " CustAddStreet = @setCustAddStreet  , " &
                                    " CustAddPostal =@setCustAddPostal   , " &
                                    " CustAddCity= @setCustAddCity  , " &
                                    " CustAddState =@setCustAddState   , " &
                                    " CustAddCountry=@setCustAddCountry    ,  " &
                                    " CustTelephone=@setCustTelephone    , " &
                                    " DeliveryAddress1=@setDeliveryAddress1  , " &
                                    " DeliveryAddress2=@setDeliveryAddress2   , " &
                                    " CustFax=@setCustFax   , " &
                                    " PrintCounter=@setPrintCounter  , " &
                                    " Source=@txtSource  , " &
                                    " SourceRef=@txtSourceRef  , " &
                                    " SourceSQLID=@txtSourceSQLID  , " &
                                    " Location=@txtLocation  , " &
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

            cmdSql.Parameters.Add(New SqlParameter("@setTermsDay", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtCustBranchCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtCustAttention", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtReferenceYour", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtReferenceOUR", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtPoNo", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtCurrency", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtExchangeRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtCustContactCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtComments", SqlDbType.NVarChar))

            cmdSql.Parameters.Add(New SqlParameter("@txtStaffCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtSupportCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtProspectID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtProject", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtSubLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtGST", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtGstRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtSequenceJump", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtValueOriginal", SqlDbType.Decimal))

            cmdSql.Parameters.Add(New SqlParameter("@txtValueBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtGstOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtGstBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtappliedOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtappliedbase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtReceiptOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtReceiptBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtCreditOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtCreditBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtBalanceOriginal", SqlDbType.NVarChar))

            cmdSql.Parameters.Add(New SqlParameter("@txtBalanceBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@lblledgername", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtSTAFFID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtENTRYDATE", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@txtGlPeriod", SqlDbType.NVarChar))

            cmdSql.Parameters.Add(New SqlParameter("@txtSalesGrp", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtCompanyGroup", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtLocateGrp", SqlDbType.NVarChar))

            cmdSql.Parameters.Add(New SqlParameter("@setPaidStatus", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setGstInclusive", SqlDbType.Bit))
            cmdSql.Parameters.Add(New SqlParameter("@SetSystemPrefix", SqlDbType.Bit))
            cmdSql.Parameters.Add(New SqlParameter("@setPurpose", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDepartment", SqlDbType.NVarChar))

            cmdSql.Parameters.Add(New SqlParameter("@setPaidOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setPaidBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setSequenceMax", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setAutoPost", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setVehNo", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDealer", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDriver", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setCustAddBlock", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setCustAddNos", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setCustAddFloor", SqlDbType.NVarChar))

            cmdSql.Parameters.Add(New SqlParameter("@setCustAddUnit", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setCustAddBuilding", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setCustAddress1", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setCustAddStreet", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setCustAddPostal", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setCustAddState", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setCustAddCity", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setCustAddCountry", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setCustTelephone", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDeliveryAddress1", SqlDbType.NVarChar))

            cmdSql.Parameters.Add(New SqlParameter("@setDeliveryAddress2", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setCustFax", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setPrintCounter", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@code", SqlDbType.Decimal))

            cmdSql.Parameters.Add(New SqlParameter("@txtSource", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtSourceRef", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtSourceSQLID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtLocation", SqlDbType.NVarChar))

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

            If vCalendarPeriod = "" Then
                If vppPeriodCurrent = "" Then
                    vCalendarPeriod = cls00Regional.Period_Calendar(vSalesDate)
                Else
                    vCalendarPeriod = vppPeriodCurrent
                End If
            End If
            cmdSql.Parameters("@txtCalendarPeriod").Value = vCalendarPeriod

            cmdSql.Parameters("@txtDocType").Value = IIf(vDocType = "", "ARIN", vDocType)
            cmdSql.Parameters("@txtDocPrefix").Value = IIf(vDocPrefix = "", "AR", vDocPrefix)
            cmdSql.Parameters("@txtSalesDate").Value = IIf(IsDate(vSalesDate), vSalesDate, DBNull.Value)
            cmdSql.Parameters("@txtDueDate").Value = IIf(IsDate(vDueDate), vDueDate, DBNull.Value)
            cmdSql.Parameters("@txtContactType").Value = vContactType
            cmdSql.Parameters("@txtCustCode").Value = vCustCode
            cmdSql.Parameters("@txtCustName").Value = vCustName
            cmdSql.Parameters("@txtTerms").Value = vTerms
            cmdSql.Parameters("@setTermsDay").Value = Val(vTermsDay)
            cmdSql.Parameters("@txtCustBranchCode").Value = vCustBranchCode
            cmdSql.Parameters("@txtCustAttention").Value = vCustAttention
            cmdSql.Parameters("@txtReferenceYour").Value = vReferenceYour
            cmdSql.Parameters("@txtReferenceOUR").Value = vReferenceOUR
            cmdSql.Parameters("@txtPoNo").Value = vPoNo
            cmdSql.Parameters("@txtCurrency").Value = vCurrency
            cmdSql.Parameters("@txtExchangeRate").Value = CDbl(Val(vExchangeRate))
            cmdSql.Parameters("@txtCustContactCode").Value = vCustContactCode
            cmdSql.Parameters("@txtComments").Value = vComments
            cmdSql.Parameters("@txtStaffCode").Value = vStaffCode
            cmdSql.Parameters("@txtSupportCode").Value = vSupportCode
            cmdSql.Parameters("@txtProspectID").Value = vProspectID
            cmdSql.Parameters("@txtProject").Value = vProject
            cmdSql.Parameters("@txtLedgerCode").Value = vLedgerCode
            cmdSql.Parameters("@txtSubLedgerCode").Value = vSubLedgerCode
            cmdSql.Parameters("@txtGST").Value = vGST
            cmdSql.Parameters("@txtGstRate").Value = CDbl(Val(vGstRate))
            cmdSql.Parameters("@txtSequenceJump").Value = vSequenceJump
            cmdSql.Parameters("@txtValueOriginal").Value = CDbl(Val(vValueOriginal))
            cmdSql.Parameters("@txtValueBase").Value = CDbl(Val(vValueBase))
            cmdSql.Parameters("@txtGstOriginal").Value = CDbl(Val(vGstOriginal))
            cmdSql.Parameters("@txtGstBase").Value = CDbl(Val(vGstBase))
            cmdSql.Parameters("@txtappliedOriginal").Value = CDbl(Val(vappliedOriginal))
            cmdSql.Parameters("@txtappliedbase").Value = CDbl(Val(vappliedbase))
            cmdSql.Parameters("@txtReceiptOriginal").Value = CDbl(Val(vReceiptOriginal))
            cmdSql.Parameters("@txtReceiptBase").Value = CDbl(Val(vReceiptBase))
            cmdSql.Parameters("@txtCreditOriginal").Value = CDbl(Val(vCreditOriginal))
            cmdSql.Parameters("@txtCreditBase").Value = CDbl(Val(vCreditBase))
            cmdSql.Parameters("@txtBalanceOriginal").Value = CDbl(Val(vBalanceOriginal))
            cmdSql.Parameters("@txtBalanceBase").Value = CDbl(Val(vBalanceBase))
            cmdSql.Parameters("@lblledgername").Value = vlblledgername
            cmdSql.Parameters("@txtSTAFFID").Value = vSTAFFID
            cmdSql.Parameters("@txtENTRYDATE").Value = Now
            cmdSql.Parameters("@txtGlPeriod").Value = cls00Regional.Period_Accounting(vCalendarPeriod)
            cmdSql.Parameters("@setPaidStatus").Value = IIf(vPaidStatus Is Nothing, "O", vPaidStatus)
            cmdSql.Parameters("@txtSalesGrp").Value = vSalesGrp
            cmdSql.Parameters("@txtCompanyGroup").Value = vCompanyGroup
            cmdSql.Parameters("@txtLocateGrp").Value = vLocateGrp
            cmdSql.Parameters("@setGstInclusive").Value = vGstInclusive
            cmdSql.Parameters("@SetSystemPrefix").Value = vSystemPrefix
            cmdSql.Parameters("@setPurpose").Value = IIf(vPurpose Is Nothing, "", vPurpose)
            cmdSql.Parameters("@setDepartment").Value = IIf(vDepartment Is Nothing, "", vDepartment)
            cmdSql.Parameters("@setPaidOriginal").Value = CDbl(Val(vPaidOriginal))
            cmdSql.Parameters("@setPaidBase").Value = CDbl(Val(vPaidBase))
            cmdSql.Parameters("@setSequenceMax").Value = Val(vSequenceMax)
            cmdSql.Parameters("@setAutoPost").Value = vAutoPost
            cmdSql.Parameters("@setVehNo").Value = IIf(vVehNo Is Nothing, "", vVehNo)
            cmdSql.Parameters("@setDealer").Value = IIf(vDealer Is Nothing, "", vDealer)
            cmdSql.Parameters("@setDriver").Value = IIf(vDriver Is Nothing, "", vDriver)
            cmdSql.Parameters("@txtSource").Value = vSource
            cmdSql.Parameters("@txtSourceRef").Value = vSourceRef
            cmdSql.Parameters("@txtSourceSQLID").Value = vSourceSQLID
            cmdSql.Parameters("@txtLocation").Value = vLocation

            Dim DSCONTACT As New DataSet
            Select Case UCase(vContactType)
                Case "COMPANY"
                    DSCONTACT = cls00Connection.getDataSet("SELECT * FROM M03COMPANY WHERE ID='" & cls00Regional.String_Filter(vCustCode) & "'")
                    If vDefaultAddress = "Y" Then
                        vCustAddBlock = GetDsValue(DSCONTACT, "ADDBlock")
                        vCustAddNos = GetDsValue(DSCONTACT, "ADDNos")
                        vCustAddFloor = GetDsValue(DSCONTACT, "ADDFloor")
                        vCustAddUnit = GetDsValue(DSCONTACT, "ADDUnit")
                        vCustAddBuilding = GetDsValue(DSCONTACT, "ADDBuilding")
                        vCustAddress1 = GetDsValue(DSCONTACT, "Address1")
                        vCustAddStreet = GetDsValue(DSCONTACT, "ADDStreet")
                        vCustAddPostal = GetDsValue(DSCONTACT, "ADDPostal")
                        vCustAddState = GetDsValue(DSCONTACT, "ADDState")
                        vCustAddCity = GetDsValue(DSCONTACT, "ADDCITY")
                        vCustAddCountry = GetDsValue(DSCONTACT, "ADDCountry")
                        vCustTelephone = GetDsValue(DSCONTACT, "telephone")
                        vCustFax = GetDsValue(DSCONTACT, "Fax")
                        vDeliveryAddress1 = ""
                        vDeliveryAddress2 = ""
                    End If
                Case "PERSON"
                    DSCONTACT = cls00Connection.getDataSet("SELECT * FROM M03PERSON WHERE ID='" & cls00Regional.String_Filter(vCustCode) & "'")
                    If vDefaultAddress = "Y" Then
                        vCustAddBlock = GetDsValue(DSCONTACT, "ADDBlock")
                        vCustAddNos = GetDsValue(DSCONTACT, "ADDNos")
                        vCustAddFloor = GetDsValue(DSCONTACT, "ADDFloor")
                        vCustAddUnit = GetDsValue(DSCONTACT, "ADDUnit")
                        vCustAddBuilding = GetDsValue(DSCONTACT, "ADDBuilding")
                        vCustAddress1 = GetDsValue(DSCONTACT, "Address1")
                        vCustAddStreet = GetDsValue(DSCONTACT, "ADDStreet")
                        vCustAddPostal = GetDsValue(DSCONTACT, "ADDPostal")
                        vCustAddState = GetDsValue(DSCONTACT, "ADDState")
                        vCustAddCity = GetDsValue(DSCONTACT, "ADDCITY")
                        vCustAddCountry = GetDsValue(DSCONTACT, "ADDCountry")
                        vCustTelephone = GetDsValue(DSCONTACT, "telhome")
                        vCustFax = GetDsValue(DSCONTACT, "TELFAX")
                        vDeliveryAddress1 = ""
                        vDeliveryAddress2 = ""
                    End If
            End Select

            cmdSql.Parameters("@setCustAddBlock").Value = vCustAddBlock
            cmdSql.Parameters("@setCustAddNos").Value = vCustAddNos
            cmdSql.Parameters("@setCustAddFloor").Value = vCustAddFloor
            cmdSql.Parameters("@setCustAddUnit").Value = vCustAddUnit
            cmdSql.Parameters("@setCustAddBuilding").Value = vCustAddBuilding
            cmdSql.Parameters("@setCustAddress1").Value = vCustAddress1
            cmdSql.Parameters("@setCustAddStreet").Value = vCustAddStreet
            cmdSql.Parameters("@setCustAddPostal").Value = vCustAddPostal
            cmdSql.Parameters("@setCustAddState").Value = vCustAddState
            cmdSql.Parameters("@setCustAddCity").Value = vCustAddCity
            cmdSql.Parameters("@setCustAddCountry").Value = vCustAddCountry
            cmdSql.Parameters("@setCustTelephone").Value = vCustTelephone
            cmdSql.Parameters("@setCustFax").Value = vCustFax
            cmdSql.Parameters("@setDeliveryAddress1").Value = vDeliveryAddress1
            cmdSql.Parameters("@setDeliveryAddress2").Value = IIf(vDeliveryAddress2 Is Nothing, "", vDeliveryAddress2)
            cmdSql.Parameters("@setPrintCounter").Value = Val(vPrintCounter)
            cmdSql.Parameters("@code").Value = vcode

            ' Execute Query
            cmdSql.ExecuteNonQuery()
            Call cls00Common.pProcessNullFields("m02Sales", vpConnStr, "CODE=" & vcode)
            pSalesHeader_InsertRecords_ForDiscountNotes = True

            ' Close Connection 
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        Catch ex As Exception
            MsgBox("<z02Sales.pSalesHeader_InsertRecords_ForDiscountNotes> " & ex.Message)
        End Try
    End Function

    Public Function pSalesHeader_InsertRecords(ByVal vVoucherNumber As String,
                                                ByVal vCalendarPeriod As String,
                                                ByVal vDocType As String,
                                                ByVal vDocPrefix As String,
                                                ByVal vSalesDate As Date,
                                                ByVal vDueDate As Date,
                                                ByVal vContactType As String,
                                                ByVal vCustCode As String,
                                                ByVal vCustName As String,
                                                ByVal vTerms As String,
                                                ByVal vTermsDay As Double,
                                                ByVal vCustBranchCode As String,
                                                ByVal vCustAttention As String,
                                                ByVal vReferenceYour As String,
                                                ByVal vReferenceOUR As String,
                                                ByVal vPoNo As String,
                                                ByVal vCurrency As String,
                                                ByVal vExchangeRate As Double,
                                                ByVal vCustContactCode As String,
                                                ByVal vComments As String,
                                                ByVal vStaffCode As String,
                                                ByVal vSupportCode As String,
                                                ByVal vProspectID As String,
                                                ByVal vProject As String,
                                                ByVal vLedgerCode As String,
                                                ByVal vSubLedgerCode As String,
                                                ByVal vGST As String,
                                                ByVal vGstRate As Double,
                                                ByVal vSequenceJump As String,
                                                ByVal vValueOriginal As Double,
                                                ByVal vValueBase As Double,
                                                ByVal vGstOriginal As Double,
                                                ByVal vGstBase As Double,
                                                ByVal vappliedOriginal As Double,
                                                ByVal vappliedbase As Double,
                                                ByVal vReceiptOriginal As Double,
                                                ByVal vReceiptBase As Double,
                                                ByVal vCreditOriginal As Double,
                                                ByVal vCreditBase As Double,
                                                ByVal vBalanceOriginal As Double,
                                                ByVal vBalanceBase As Double,
                                                ByVal vlblledgername As String,
                                                ByVal vSTAFFID As String,
                                                ByVal vENTRYDATE As Date,
                                                ByVal vGlPeriod As String,
                                                ByVal vPaidStatus As String,
                                                ByVal vSalesGrp As String,
                                                ByVal vCompanyGroup As String,
                                                ByVal vLocateGrp As String,
                                                ByVal vGstInclusive As Double,
                                                ByVal vSystemPrefix As Double,
                                                ByVal vPurpose As String,
                                                ByVal vDepartment As String,
                                                ByVal vPaidOriginal As Double,
                                                ByVal vPaidBase As Double,
                                                ByVal vSequenceMax As Double,
                                                ByVal vAutoPost As Double,
                                                ByVal vVehNo As String,
                                                ByVal vDealer As String,
                                                ByVal vDriver As String,
                                                ByVal vDefaultAddress As String,
                                                ByVal vCustAddBlock As String,
                                                ByVal vCustAddNos As String,
                                                ByVal vCustAddFloor As String,
                                                ByVal vCustAddUnit As String,
                                                ByVal vCustAddBuilding As String,
                                                ByVal vCustAddress1 As String,
                                                ByVal vCustAddStreet As String,
                                                ByVal vCustAddPostal As String,
                                                ByVal vCustAddState As String,
                                                ByVal vCustAddCity As String,
                                                ByVal vCustAddCountry As String,
                                                ByVal vCustTelephone As String,
                                                ByVal vDeliveryAddress1 As String,
                                                ByVal vDeliveryAddress2 As String,
                                                ByVal vCustFax As String,
                                                ByVal vPrintCounter As Double,
                                                ByVal vcode As String,
                                                Optional ByVal pSourceRef As String = "") As Boolean
        pSalesHeader_InsertRecords = False

        Dim strSql As String = "UPDATE m02Sales set " &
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
                                    " TermsDay=@setTermsDay , " &
                                    " CustBranchCode=@txtCustBranchCode , " &
                                    " CustAttention=@txtCustAttention , " &
                                    " ReferenceYour =@txtReferenceYour, " &
                                    " ReferenceOUR =@txtReferenceOUR, " &
                                    " PoNo = @txtPoNo, " &
                                    " Currency=@txtCurrency , " &
                                    " ExchangeRate = @txtExchangeRate, " &
                                    " CustContactCode=@txtCustContactCode , " &
                                    " Comments =@txtComments, " &
                                    " StaffCode= @txtStaffCode , " &
                                    " SupportCode= @txtSupportCode , " &
                                    " ProspectID=@txtProspectID , " &
                                    " Project=@txtProject , " &
                                    " LedgerCode = @txtLedgerCode, " &
                                    " SubLedgerCode =@txtSubLedgerCode, " &
                                    " GST= @txtGST , " &
                                    " GSTRate= @txtGSTRATE , " &
                                    " SequenceJump=@txtSequenceJump , " &
                                    " ValueOriginal =@txtValueOriginal, " &
                                    " ValueBase = @txtValueBase, " &
                                    " GstOriginal= @txtGstOriginal , " &
                                    " GstBase =@txtGstBase, " &
                                    " appliedOriginal= @txtappliedOriginal , " &
                                    " appliedbase =@txtappliedbase, " &
                                    " ReceiptOriginal =@txtReceiptOriginal, " &
                                    " ReceiptBase= @txtReceiptBase , " &
                                    " CreditOriginal =@txtCreditOriginal, " &
                                    " CreditBase= @txtCreditBase , " &
                                    " BalanceOriginal=@txtBalanceOriginal , " &
                                    " BalanceBase =@txtBalanceBase, " &
                                    " LEDGERNAME =@lblledgername,  " &
                                    " STAFFID=@txtSTAFFID , " &
                                    " ENTRYDATE= @txtENTRYDATE , " &
                                    " GlPeriod =@txtGlPeriod, " &
                                    " SalesGrp =@txtSalesGrp, " &
                                    " CompanyGroup =@txtCompanyGroup, " &
                                    " LocateGrp =@txtLocateGrp, " &
                                    " PaidStatus =@setPaidStatus , " &
                                    " GstInclusive= @setGstInclusive , " &
                                    " SystemPrefix= @SetSystemPrefix, " &
                                    " Purpose =@setPurpose  , " &
                                    " Department=@setDepartment   ,  " &
                                    " PaidOriginal =@setPaidOriginal  , " &
                                    " PaidBase=@setPaidBase   , " &
                                    " SequenceMax =@setSequenceMax  ,  " &
                                    " AutoPost =@setAutoPost , " &
                                    " VehNo =@setVehNo  , " &
                                    " Dealer=@setDealer   , " &
                                    " Driver=@setDriver  , " &
                                    " CustAddBlock=@setCustAddBlock  , " &
                                    " CustAddNos=@setCustAddNos , " &
                                    " CustAddFloor=@setCustAddFloor  , " &
                                    " CustAddUnit=@setCustAddUnit    , " &
                                    " CustAddBuilding=@setCustAddBuilding   , " &
                                    " CustAddress1= @setCustAddress1   , " &
                                    " CustAddStreet = @setCustAddStreet  , " &
                                    " CustAddPostal =@setCustAddPostal   , " &
                                    " CustAddCity= @setCustAddCity  , " &
                                    " CustAddState =@setCustAddState   , " &
                                    " CustAddCountry=@setCustAddCountry    ,  " &
                                    " CustTelephone=@setCustTelephone    , " &
                                    " DeliveryAddress1=@setDeliveryAddress1  , " &
                                    " DeliveryAddress2=@setDeliveryAddress2   , " &
                                    " CustFax=@setCustFax   , " &
                                    " PrintCounter=@setPrintCounter  , " &
                                    " PostStatus ='O'," &
                                    " WebCreateDeviceID = @txtWebCreateDeviceID, " &
                                    " WebCreateSource = @txtWebCreateSource, " &
                                    " CreateDeviceID = @txtCreateDeviceID, " &
                                    " CreateSource = @txtCreateSource, " &
                                    " FlowFrom = @txtFlowFrom, " &
                                    " FlowTo = @txtFlowTo, " &
                                    " EditSource = @txtEditSource, " &
                                    " SourceRef = @txtSourceRef, " &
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

            cmdSql.Parameters.Add(New SqlParameter("@setTermsDay", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtCustBranchCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtCustAttention", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtReferenceYour", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtReferenceOUR", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtPoNo", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtCurrency", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtExchangeRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtCustContactCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtComments", SqlDbType.NVarChar))

            cmdSql.Parameters.Add(New SqlParameter("@txtStaffCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtSupportCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtProspectID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtProject", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtSubLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtGST", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtGstRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtSequenceJump", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtValueOriginal", SqlDbType.Decimal))

            cmdSql.Parameters.Add(New SqlParameter("@txtValueBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtGstOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtGstBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtappliedOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtappliedbase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtReceiptOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtReceiptBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtCreditOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtCreditBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtBalanceOriginal", SqlDbType.NVarChar))

            cmdSql.Parameters.Add(New SqlParameter("@txtBalanceBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@lblledgername", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtSTAFFID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtENTRYDATE", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@txtGlPeriod", SqlDbType.NVarChar))

            cmdSql.Parameters.Add(New SqlParameter("@txtSalesGrp", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtCompanyGroup", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtLocateGrp", SqlDbType.NVarChar))

            cmdSql.Parameters.Add(New SqlParameter("@setPaidStatus", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setGstInclusive", SqlDbType.Bit))
            cmdSql.Parameters.Add(New SqlParameter("@SetSystemPrefix", SqlDbType.Bit))
            cmdSql.Parameters.Add(New SqlParameter("@setPurpose", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDepartment", SqlDbType.NVarChar))

            cmdSql.Parameters.Add(New SqlParameter("@setPaidOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setPaidBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setSequenceMax", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setAutoPost", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setVehNo", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDealer", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDriver", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setCustAddBlock", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setCustAddNos", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setCustAddFloor", SqlDbType.NVarChar))

            cmdSql.Parameters.Add(New SqlParameter("@setCustAddUnit", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setCustAddBuilding", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setCustAddress1", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setCustAddStreet", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setCustAddPostal", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setCustAddState", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setCustAddCity", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setCustAddCountry", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setCustTelephone", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDeliveryAddress1", SqlDbType.NVarChar))

            cmdSql.Parameters.Add(New SqlParameter("@setDeliveryAddress2", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setCustFax", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setPrintCounter", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@code", SqlDbType.Decimal))

            cmdSql.Parameters.Add(New SqlParameter("@txtSourceRef", SqlDbType.NVarChar))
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

            cmdSql.Parameters("@txtDocType").Value = IIf(vDocType = "", "ARIN", vDocType)
            cmdSql.Parameters("@txtDocPrefix").Value = IIf(vDocPrefix = "", "AR", vDocPrefix)
            cmdSql.Parameters("@txtSalesDate").Value = IIf(IsDate(vSalesDate), vSalesDate, DBNull.Value)
            cmdSql.Parameters("@txtDueDate").Value = IIf(IsDate(vDueDate), vDueDate, DBNull.Value)
            cmdSql.Parameters("@txtContactType").Value = vContactType
            cmdSql.Parameters("@txtCustCode").Value = vCustCode
            cmdSql.Parameters("@txtCustName").Value = vCustName
            cmdSql.Parameters("@txtTerms").Value = vTerms
            cmdSql.Parameters("@setTermsDay").Value = Val(vTermsDay)
            cmdSql.Parameters("@txtCustBranchCode").Value = vCustBranchCode
            cmdSql.Parameters("@txtCustAttention").Value = vCustAttention
            cmdSql.Parameters("@txtReferenceYour").Value = vReferenceYour
            cmdSql.Parameters("@txtReferenceOUR").Value = vReferenceOUR
            cmdSql.Parameters("@txtPoNo").Value = vPoNo
            cmdSql.Parameters("@txtCurrency").Value = vCurrency
            cmdSql.Parameters("@txtExchangeRate").Value = CDbl(Val(vExchangeRate))
            cmdSql.Parameters("@txtCustContactCode").Value = vCustContactCode
            cmdSql.Parameters("@txtComments").Value = vComments
            cmdSql.Parameters("@txtStaffCode").Value = vStaffCode
            cmdSql.Parameters("@txtSupportCode").Value = vSupportCode
            cmdSql.Parameters("@txtProspectID").Value = vProspectID
            cmdSql.Parameters("@txtProject").Value = vProject
            cmdSql.Parameters("@txtLedgerCode").Value = IIf(vLedgerCode = "", vppLedgerAr, vLedgerCode)
            cmdSql.Parameters("@txtSubLedgerCode").Value = IIf(vSubLedgerCode = "", vppSubLedgerAR, vSubLedgerCode)
            cmdSql.Parameters("@txtGST").Value = vGST
            cmdSql.Parameters("@txtGstRate").Value = CDbl(Val(vGstRate))
            cmdSql.Parameters("@txtSequenceJump").Value = vSequenceJump
            cmdSql.Parameters("@txtValueOriginal").Value = CDbl(Val(vValueOriginal))
            cmdSql.Parameters("@txtValueBase").Value = CDbl(Val(vValueBase))
            cmdSql.Parameters("@txtGstOriginal").Value = CDbl(Val(vGstOriginal))
            cmdSql.Parameters("@txtGstBase").Value = CDbl(Val(vGstBase))
            cmdSql.Parameters("@txtappliedOriginal").Value = CDbl(Val(vappliedOriginal))
            cmdSql.Parameters("@txtappliedbase").Value = CDbl(Val(vappliedbase))
            cmdSql.Parameters("@txtReceiptOriginal").Value = CDbl(Val(vReceiptOriginal))
            cmdSql.Parameters("@txtReceiptBase").Value = CDbl(Val(vReceiptBase))
            cmdSql.Parameters("@txtCreditOriginal").Value = CDbl(Val(vCreditOriginal))
            cmdSql.Parameters("@txtCreditBase").Value = CDbl(Val(vCreditBase))
            cmdSql.Parameters("@txtBalanceOriginal").Value = CDbl(Val(vBalanceOriginal))
            cmdSql.Parameters("@txtBalanceBase").Value = CDbl(Val(vBalanceBase))
            cmdSql.Parameters("@lblledgername").Value = vlblledgername
            cmdSql.Parameters("@txtSTAFFID").Value = vSTAFFID
            cmdSql.Parameters("@txtENTRYDATE").Value = Now
            cmdSql.Parameters("@txtGlPeriod").Value = cls00Regional.Period_Accounting(vCalendarPeriod)
            cmdSql.Parameters("@setPaidStatus").Value = IIf(vPaidStatus Is Nothing, "O", vPaidStatus)
            cmdSql.Parameters("@txtSalesGrp").Value = vSalesGrp
            cmdSql.Parameters("@txtCompanyGroup").Value = vCompanyGroup
            cmdSql.Parameters("@txtLocateGrp").Value = vLocateGrp
            cmdSql.Parameters("@setGstInclusive").Value = vGstInclusive
            cmdSql.Parameters("@SetSystemPrefix").Value = vSystemPrefix
            cmdSql.Parameters("@setPurpose").Value = IIf(vPurpose Is Nothing, "", vPurpose)
            cmdSql.Parameters("@setDepartment").Value = IIf(vDepartment Is Nothing, "", vDepartment)
            cmdSql.Parameters("@setPaidOriginal").Value = CDbl(Val(vPaidOriginal))
            cmdSql.Parameters("@setPaidBase").Value = CDbl(Val(vPaidBase))
            cmdSql.Parameters("@setSequenceMax").Value = Val(vSequenceMax)
            cmdSql.Parameters("@setAutoPost").Value = vAutoPost
            cmdSql.Parameters("@setVehNo").Value = IIf(vVehNo Is Nothing, "", vVehNo)
            cmdSql.Parameters("@setDealer").Value = IIf(vDealer Is Nothing, "", vDealer)
            cmdSql.Parameters("@setDriver").Value = IIf(vDriver Is Nothing, "", vDriver)
            cmdSql.Parameters("@txtSourceRef").Value = pSourceRef

            Dim DSCONTACT As New DataSet
            Select Case UCase(vContactType)
                Case "COMPANY"
                    DSCONTACT = cls00Connection.getDataSet("SELECT * FROM M03COMPANY WHERE ID='" & cls00Regional.String_Filter(vCustCode) & "'")
                    If vDefaultAddress = "Y" Then
                        vCustAddBlock = GetDsValue(DSCONTACT, "ADDBlock")
                        vCustAddNos = GetDsValue(DSCONTACT, "ADDNos")
                        vCustAddFloor = GetDsValue(DSCONTACT, "ADDFloor")
                        vCustAddUnit = GetDsValue(DSCONTACT, "ADDUnit")
                        vCustAddBuilding = GetDsValue(DSCONTACT, "ADDBuilding")
                        vCustAddress1 = GetDsValue(DSCONTACT, "Address1")
                        vCustAddStreet = GetDsValue(DSCONTACT, "ADDStreet")
                        vCustAddPostal = GetDsValue(DSCONTACT, "ADDPostal")
                        vCustAddState = GetDsValue(DSCONTACT, "ADDState")
                        vCustAddCity = GetDsValue(DSCONTACT, "ADDCITY")
                        vCustAddCountry = GetDsValue(DSCONTACT, "ADDCountry")
                        vCustTelephone = GetDsValue(DSCONTACT, "telephone")
                        vCustFax = GetDsValue(DSCONTACT, "Fax")
                        vDeliveryAddress1 = ""
                        vDeliveryAddress2 = ""
                    End If
                Case "PERSON"
                    DSCONTACT = cls00Connection.getDataSet("SELECT * FROM M03PERSON WHERE ID='" & cls00Regional.String_Filter(vCustCode) & "'")
                    If vDefaultAddress = "Y" Then
                        vCustAddBlock = GetDsValue(DSCONTACT, "ADDBlock")
                        vCustAddNos = GetDsValue(DSCONTACT, "ADDNos")
                        vCustAddFloor = GetDsValue(DSCONTACT, "ADDFloor")
                        vCustAddUnit = GetDsValue(DSCONTACT, "ADDUnit")
                        vCustAddBuilding = GetDsValue(DSCONTACT, "ADDBuilding")
                        vCustAddress1 = GetDsValue(DSCONTACT, "Address1")
                        vCustAddStreet = GetDsValue(DSCONTACT, "ADDStreet")
                        vCustAddPostal = GetDsValue(DSCONTACT, "ADDPostal")
                        vCustAddState = GetDsValue(DSCONTACT, "ADDState")
                        vCustAddCity = GetDsValue(DSCONTACT, "ADDCITY")
                        vCustAddCountry = GetDsValue(DSCONTACT, "ADDCountry")
                        vCustTelephone = GetDsValue(DSCONTACT, "telhome")
                        vCustFax = GetDsValue(DSCONTACT, "TELFAX")
                        vDeliveryAddress1 = ""
                        vDeliveryAddress2 = ""
                    End If
            End Select

            cmdSql.Parameters("@setCustAddBlock").Value = vCustAddBlock
            cmdSql.Parameters("@setCustAddNos").Value = vCustAddNos
            cmdSql.Parameters("@setCustAddFloor").Value = vCustAddFloor
            cmdSql.Parameters("@setCustAddUnit").Value = vCustAddUnit
            cmdSql.Parameters("@setCustAddBuilding").Value = vCustAddBuilding
            cmdSql.Parameters("@setCustAddress1").Value = vCustAddress1
            cmdSql.Parameters("@setCustAddStreet").Value = vCustAddStreet
            cmdSql.Parameters("@setCustAddPostal").Value = vCustAddPostal
            cmdSql.Parameters("@setCustAddState").Value = vCustAddState
            cmdSql.Parameters("@setCustAddCity").Value = vCustAddCity
            cmdSql.Parameters("@setCustAddCountry").Value = vCustAddCountry
            cmdSql.Parameters("@setCustTelephone").Value = vCustTelephone
            cmdSql.Parameters("@setCustFax").Value = vCustFax
            cmdSql.Parameters("@setDeliveryAddress1").Value = vDeliveryAddress1
            cmdSql.Parameters("@setDeliveryAddress2").Value = IIf(vDeliveryAddress2 Is Nothing, "", vDeliveryAddress2)
            cmdSql.Parameters("@setPrintCounter").Value = Val(vPrintCounter)
            cmdSql.Parameters("@code").Value = vcode

            ' Execute Query
            cmdSql.ExecuteNonQuery()
            pSalesHeader_InsertRecords = True

            ' Close Connection 
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        Catch ex As Exception
            MsgBox("<f02SalesEdit.pAddRecord> " & ex.Message)
        End Try
    End Function

    Public Function pSalesDetails_InsertRecords_ForDiscountNote(ByVal DVoucherNumber As String,
                                                                           ByVal DSequence As String,
                                                                           ByVal DSubCode As String,
                                                                           ByVal DLedgerCode As String,
                                                                           ByVal DSubLedgerCode As String,
                                                                           ByVal DSONUMBER As String,
                                                                           ByVal DRefType As String,
                                                                           ByVal DGst As String,
                                                                           ByVal DGstRate As Decimal,
                                                                           ByVal DExchangeRate As Decimal,
                                                                           ByVal DOriginalCurrency As String,
                                                                           ByVal DQuantity As Decimal,
                                                                           ByVal DUnitMs As String,
                                                                           ByVal DUnitOriginal As Decimal,
                                                                           ByVal DUnitBase As Decimal,
                                                                           ByVal DDiscP As Decimal,
                                                                           ByVal DTaxBase As Decimal,
                                                                           ByVal DGstOriginal As Decimal,
                                                                           ByVal DGstBase As Decimal,
                                                                           ByVal DValueOriginal As Decimal,
                                                                           ByVal DValueBase As Decimal,
                                                                           ByVal DAppliedOriginal As Decimal,
                                                                           ByVal DAppliedBase As Decimal,
                                                                           ByVal DDescription As String,
                                                                           ByVal DComments As String,
                                                                           ByVal DGroupId As String,
                                                                           ByVal DDetailID As String,
                                                                           ByVal DGrpDetName As String,
                                                                           ByVal DManualSlsCost As String,
                                                                           ByVal DAvgCost As Decimal,
                                                                           ByVal DCostValue As Decimal,
                                                                           ByVal DTrCode As String,
                                                                           ByVal DSubCat As String,
                                                                           ByVal DMainRefCode As String,
                                                                           ByVal DCOSTCODE As String,
                                                                           ByVal DItemCode As String,
                                                                           ByVal DClaimReten As String,
                                                                           ByVal DDepartment As String,
                                                                           ByVal DSubTaxCode As String,
                                                                           ByVal DsubUnitOriginal As Decimal,
                                                                           ByVal DsubValueOriginal As Decimal,
                                                                           ByVal DSubGSTOriginal As Decimal,
                                                                           ByVal DSubUnitBase As Decimal,
                                                                           ByVal DsubValueBase As Decimal,
                                                                           ByVal DsubGSTBase As Decimal,
                                                                           ByVal DSubGstRate As Decimal,
                                                                           ByVal DsubTaxBase As Decimal,
                                                                           ByVal DVONumber As String,
                                                                           ByVal DSTAFFID As String,
                                                                           ByVal DEntryDate As Date,
                                                                           ByVal DLastAddEdit As Date,
                                                                           ByVal DLastAddEditstaff As String,
                                                                           ByVal DSourceRefSQL As String,
                                                                           ByVal DSoCode As Decimal,
                                                                           ByVal DCode As Decimal,
                                                                           Optional ByVal Calculatebackwards As Boolean = False, Optional ByVal isAR2IOSE As Boolean = False) As Boolean
        pSalesDetails_InsertRecords_ForDiscountNote = False

        If DVoucherNumber = "" Then Exit Function

        Dim conn As New SqlConnection(vpConnStr)

        Try
            Dim strSql As String = " UPDATE m02SalesDet SET " &
                                    " VoucherNumber =@txtDVoucherNumber, " &
                                    " SourceRefSQL =@txtDSourceRefSQL, " &
                                    " Sequence =@txtDSequence," &
                                    " SubCode=@txtDSubCode," &
                                    " LedgerCode=@txtDLedgerCode , " &
                                    " SubLedgerCode=@txtDSubLedgerCode , " &
                                    " SONUMBER=@txtDSONUMBER , " &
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
                                    " GroupId=@txtDGroupId ," &
                                    " DetailID=@txtDDetailID ," &
                                    " GrpDetName=@txtDGrpDetName ," &
                                    " ManualSlsCost=@setDManualSlsCost  ," &
                                    " AvgCost =@txtDAvgCost  ," &
                                    " CostValue =@txtDCostValue  ," &
                                    " TrCode =@setDTrCode  ," &
                                    " SubCat =@setDSubCat  ," &
                                    " MainRefCode =@setDMainRefCode  ," &
                                    " CostCode =@txtDCOSTCODE  ," &
                                    " ItemCode =@txtDItemCode  ," &
                                    " ClaimReten =@setDClaimReten  ," &
                                    " Department =@setDDepartment  ," &
                                    " SubTaxCode =@setSubTaxCode  ," &
                                    " subUnitOriginal =@setDsubUnitOriginal  ," &
                                    " subValueOriginal =@setDsubValueOriginal  ," &
                                    " SubGSTOriginal  =@setDSubGSTOriginal   ," &
                                    " SubUnitBase  =@setDSubUnitBase   ," &
                                    " subValueBase  =@setDsubValueBase   ," &
                                    " subGSTBase  =@setDsubGSTBase   ," &
                                    " SubGstRate  =@setDSubGstRate   ," &
                                    " subTaxBase  =@setDsubTaxBase   ," &
                                    " VONumber  =@setDVONumber , " &
                                    " STAFFID=@vSTAFFID," &
                                    " EntryDate=@vEntryDate," &
                                    " LastAddEdit=@vLastAddEdit," &
                                    " LastAddEditstaff=@vLastAddEditstaff," &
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
                                    " SoCode=@setSoCode  " &
                                    " WHERE Code =@Code "

            ' Establish Connection
            conn.Open()

            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            Dim dsLength As New DataSet
            dsLength = pGetTableFields("m02SalesDet", vpConnStr)

            ' Add Parameters

            cmdSql.Parameters.Add(New SqlParameter("@txtDGstRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDExchangeRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDQuantity", SqlDbType.Decimal))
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
            cmdSql.Parameters.Add(New SqlParameter("@txtDAvgCost", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDCostValue", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setDsubUnitOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setDsubValueOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setDSubGSTOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setDSubUnitBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setDsubValueBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setDsubGSTBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setDSubGstRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setDsubTaxBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vEntryDate", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@vLastAddEdit", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@setSoCode", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal))

            cmdSql.Parameters.Add(New SqlParameter("@txtDSourceRefSQL", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDVoucherNumber", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSequence", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSONUMBER", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDRefType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGst", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDOriginalCurrency", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDUnitMs", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDDescription", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDComments", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGroupId", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDDetailID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGrpDetName", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDManualSlsCost", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDTrCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDSubCat", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDMainRefCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDCOSTCODE", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDItemCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDClaimReten", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDDepartment", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setSubTaxCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDVONumber", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vSTAFFID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vLastAddEditstaff", SqlDbType.NVarChar))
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
            cmdSql.Parameters("@txtDVoucherNumber").Value = Strings.Left(DVoucherNumber, pGetFieldLength(dsLength, "VoucherNumber"))
            Dim DsHeader As New DataSet
            DsHeader = cls00Connection.getDataSet("select * from m02sales where vouchernumber='" & cls00Regional.String_Filter(DVoucherNumber) & "'")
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
            cmdSql.Parameters("@txtDSequence").Value = Strings.Left(DSequence, pGetFieldLength(dsLength, "Sequence"))
            cmdSql.Parameters("@txtDSubCode").Value = Strings.Left(DSubCode, pGetFieldLength(dsLength, "SubCode"))
            cmdSql.Parameters("@txtDLedgerCode").Value = Strings.Left(DLedgerCode, pGetFieldLength(dsLength, "LedgerCode"))
            cmdSql.Parameters("@txtDSubLedgerCode").Value = Strings.Left(DSubLedgerCode, pGetFieldLength(dsLength, "SubLedgerCode"))
            cmdSql.Parameters("@txtDSONUMBER").Value = Strings.Left(DSONUMBER, pGetFieldLength(dsLength, "SONUMBER"))
            cmdSql.Parameters("@txtDRefType").Value = Strings.Left(DRefType, pGetFieldLength(dsLength, "RefType"))
            cmdSql.Parameters("@txtDSourceRefSQL").Value = CDec(DSourceRefSQL)

            If DExchangeRate = 0 Then
                DExchangeRate = Val(DsHeader.Tables(0).Rows(0)!ExchangeRate & "")
            End If
            If DExchangeRate = 0 Then
                DExchangeRate = 1
            End If
            If DGst = "" Then
                If vppGstRegNos = "" Then
                    DGst = "NA"
                ElseIf DsHeader.Tables(0).Rows(0)!Gst.ToString <> "" Then
                    DGst = DsHeader.Tables(0).Rows(0)!Gst.ToString
                    DGstRate = Val(DsHeader.Tables(0).Rows(0)!GstRate & "")
                    If DGst = "SR" And DGstRate = 0 Then
                        DSubGstRate = cls00GST.m02Period_GstRate(DsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString)
                        If DGstRate = 0 Then
                            DGstRate = vppGstSrRate
                        End If
                        DSubTaxCode = cls00GST.m02Period_GstSubTaxCode(DsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString)
                    End If
                End If
            Else
                DGstRate = cls00GST.Gst_Rate(DGst)
            End If
            If DQuantity = 0 Then
                DQuantity = 1
            End If
            If isAR2IOSE = True Then
                DGstOriginal = 0
                DGstBase = 0
            End If
            If Calculatebackwards = False Then
                'Calculate amount Function
                Dim boolGstInclusive As Boolean = False
                boolGstInclusive = DsHeader.Tables(0).Rows(0)!GstInclusive.ToString

                If boolGstInclusive Then
                    DAppliedOriginal = cls00Regional.Number_Round(DUnitOriginal * DQuantity, 2)
                    DGstOriginal = cls00Regional.Number_Round(DAppliedOriginal * (DGstRate / (100 + DGstRate)), 2)
                    DValueOriginal = DAppliedOriginal - DGstOriginal
                    DAppliedBase = cls00Regional.Number_Round(DUnitBase * DQuantity, 2)
                    DGstBase = cls00Regional.Number_Round(DAppliedBase * (DGstRate / (100 + DGstRate)), 2)
                    DValueBase = DAppliedBase - DGstBase
                    DTaxBase = DValueBase
                Else
                    DValueOriginal = cls00Regional.Number_Round(DUnitOriginal * DQuantity, 2)
                    DValueBase = cls00Regional.Number_Round(DUnitBase * DQuantity, 2)
                    DTaxBase = DValueBase
                    DGstOriginal = cls00Regional.Number_Round(DValueOriginal * (DGstRate / 100), 2)
                    DGstBase = cls00Regional.Number_Round(DValueBase * (DGstRate / 100), 2)
                    DAppliedOriginal = DValueOriginal + DGstOriginal
                    DAppliedBase = DValueBase + DGstBase
                End If

                'If boolGstInclusive = True Then
                '    DUnitBase = cls00Regional.Number_Round(Val(DExchangeRate) * Val(DUnitOriginal), 4)
                '    DAppliedOriginal = cls00Regional.Number_Round(Val(DQuantity) * Val(DUnitOriginal) * (100 - Val(DDiscP)) / 100, 2)
                '    DAppliedBase = cls00Regional.Number_Round(Val(DQuantity) * Val(DUnitBase) * (100 - Val(DDiscP)) / 100, 2)
                '    DGstOriginal = cls00Regional.Number_Round(DAppliedOriginal * (DGstRate / 100), 2)
                '    DGstBase = cls00Regional.Number_Round(DAppliedBase * (DGstRate / 100), 2)

                '    DValueOriginal = Val(DAppliedOriginal) - Val(DGstOriginal)
                '    DValueBase = Val(DAppliedBase) - Val(DGstBase)
                '    DTaxBase = Val(DValueBase)
                'Else
                '    DUnitBase = cls00Regional.Number_Round(Val(DExchangeRate) * Val(DUnitOriginal), 4)
                '    DValueOriginal = cls00Regional.Number_Round(Val(DQuantity) * Val(DUnitOriginal) * (100 - Val(DDiscP)) / 100, 2)
                '    DValueBase = cls00Regional.Number_Round(Val(DQuantity) * Val(DUnitBase) * (100 - Val(DDiscP)) / 100, 2)
                '    DTaxBase = Val(DValueBase)

                '    DGstOriginal = cls00Regional.Number_Round(DValueOriginal * (DGstRate / 100), 2)
                '    DGstBase = cls00Regional.Number_Round(DValueBase * (DGstRate / 100), 2)

                '    DAppliedOriginal = Val(DValueOriginal) + Val(DGstOriginal)
                '    DAppliedBase = Val(DValueBase) + Val(DGstBase)
                'End If
            End If

            cmdSql.Parameters("@txtDGst").Value = Strings.Left(DGst, pGetFieldLength(dsLength, "Gst"))
            cmdSql.Parameters("@txtDGstRate").Value = DGstRate
            cmdSql.Parameters("@txtDExchangeRate").Value = DExchangeRate
            If DOriginalCurrency = "" Then
                DOriginalCurrency = DsHeader.Tables(0).Rows(0)!Currency.ToString
            End If
            cmdSql.Parameters("@txtDOriginalCurrency").Value = Strings.Left(DOriginalCurrency, pGetFieldLength(dsLength, "Currency"))
            cmdSql.Parameters("@txtDQuantity").Value = DQuantity
            cmdSql.Parameters("@txtDUnitMs").Value = Strings.Left(DUnitMs, pGetFieldLength(dsLength, "UnitMs"))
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
            cmdSql.Parameters("@txtDDescription").Value = Strings.Left(DDescription, pGetFieldLength(dsLength, "Description"))
            cmdSql.Parameters("@txtDComments").Value = Strings.Left(DComments, pGetFieldLength(dsLength, "Comments"))
            cmdSql.Parameters("@txtDAvgCost").Value = DAvgCost
            cmdSql.Parameters("@txtDCostValue").Value = DCostValue
            cmdSql.Parameters("@setDsubUnitOriginal").Value = DsubUnitOriginal
            cmdSql.Parameters("@setDsubValueOriginal").Value = DsubValueOriginal
            cmdSql.Parameters("@setDSubGSTOriginal").Value = DSubGSTOriginal
            cmdSql.Parameters("@setDSubUnitBase").Value = DSubUnitBase
            cmdSql.Parameters("@setDsubValueBase").Value = DsubValueBase
            cmdSql.Parameters("@setDsubGSTBase").Value = DsubGSTBase
            cmdSql.Parameters("@setDSubGstRate").Value = DSubGstRate
            cmdSql.Parameters("@setDsubTaxBase").Value = DsubTaxBase
            cmdSql.Parameters("@txtDGroupId").Value = Strings.Left(DGroupId, pGetFieldLength(dsLength, "GroupId"))
            cmdSql.Parameters("@txtDDetailID").Value = Strings.Left(DDetailID, pGetFieldLength(dsLength, "DetailID"))
            cmdSql.Parameters("@txtDGrpDetName").Value = Strings.Left(DGrpDetName, pGetFieldLength(dsLength, "GrpDetName"))
            If DManualSlsCost = "" Then
                DManualSlsCost = "N"
            End If
            cmdSql.Parameters("@setDManualSlsCost").Value = Strings.Left(DManualSlsCost, pGetFieldLength(dsLength, "ManualSlsCost"))
            cmdSql.Parameters("@setDTrCode").Value = Strings.Left(DTrCode, pGetFieldLength(dsLength, "TrCode"))
            cmdSql.Parameters("@setDSubCat").Value = Strings.Left(DSubCat, pGetFieldLength(dsLength, "SubCat"))
            cmdSql.Parameters("@setDMainRefCode").Value = Strings.Left(DMainRefCode, pGetFieldLength(dsLength, "MainRefCode"))
            cmdSql.Parameters("@txtDCOSTCODE").Value = Strings.Left(DCOSTCODE, pGetFieldLength(dsLength, "COSTCODE"))
            cmdSql.Parameters("@txtDItemCode").Value = Strings.Left(DItemCode, pGetFieldLength(dsLength, "ItemCode"))
            cmdSql.Parameters("@setDClaimReten").Value = Strings.Left(DClaimReten, pGetFieldLength(dsLength, "ClaimReten"))
            If DDepartment = "" Then
                DDepartment = DsHeader.Tables(0).Rows(0)!Department.ToString()
            End If
            cmdSql.Parameters("@setDDepartment").Value = Strings.Left(DDepartment, pGetFieldLength(dsLength, "Department"))
            cmdSql.Parameters("@setSubTaxCode").Value = Strings.Left(DSubTaxCode, pGetFieldLength(dsLength, "SubTaxCode"))
            cmdSql.Parameters("@setDVONumber").Value = Strings.Left(DVONumber, pGetFieldLength(dsLength, "VONumber"))
            cmdSql.Parameters("@vSTAFFID").Value = Strings.Left(cls00Regional.Nothing_toString(vpStaffId), pGetFieldLength(dsLength, "STAFFID"))
            cmdSql.Parameters("@vEntryDate").Value = Now
            cmdSql.Parameters("@vLastAddEdit").Value = Now
            cmdSql.Parameters("@vLastAddEditstaff").Value = Strings.Left(cls00Regional.Nothing_toString(vpStaffId), pGetFieldLength(dsLength, "LastAddEditstaff"))
            cmdSql.Parameters("@setSoCode").Value = Val(DSoCode)
            cmdSql.Parameters("@Code").Value = DCode
            ' Execute Query
            cmdSql.ExecuteNonQuery()
            pSalesDetails_InsertRecords_ForDiscountNote = True
        Catch ex As Exception
            MsgBox("<f02SalesEditDet.pSalesDetails_InsertRecords_ForDiscountNote> " & ex.Message)
        Finally
            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        End Try
    End Function
    Public Function pSalesDetails_InsertRecords(ByVal DPreSetPrice As Decimal,
                                                ByVal DVoucherNumber As String,
                                                ByVal DSequence As String,
                                                ByVal DSubCode As String,
                                                ByVal DLedgerCode As String,
                                                ByVal DSubLedgerCode As String,
                                                ByVal DSONUMBER As String,
                                                ByVal DRefType As String,
                                                ByVal DGst As String,
                                                ByVal DGstRate As Decimal,
                                                ByVal DExchangeRate As Decimal,
                                                ByVal DOriginalCurrency As String,
                                                ByVal DQuantity As Decimal,
                                                ByVal DUnitMs As String,
                                                ByVal DUnitOriginal As Decimal,
                                                ByVal DUnitBase As Decimal,
                                                ByVal DDiscP As Decimal,
                                                ByVal DTaxBase As Decimal,
                                                ByVal DGstOriginal As Decimal,
                                                ByVal DGstBase As Decimal,
                                                ByVal DValueOriginal As Decimal,
                                                ByVal DValueBase As Decimal,
                                                ByVal DAppliedOriginal As Decimal,
                                                ByVal DAppliedBase As Decimal,
                                                ByVal DDescription As String,
                                                ByVal DComments As String,
                                                ByVal DGroupId As String,
                                                ByVal DDetailID As String,
                                                ByVal DGrpDetName As String,
                                                ByVal DManualSlsCost As String,
                                                ByVal DAvgCost As Decimal,
                                                ByVal DCostValue As Decimal,
                                                ByVal DTrCode As String,
                                                ByVal DSubCat As String,
                                                ByVal DMainRefCode As String,
                                                ByVal DCOSTCODE As String,
                                                ByVal DItemCode As String,
                                                ByVal DClaimReten As String,
                                                ByVal DDepartment As String,
                                                ByVal DSubTaxCode As String,
                                                ByVal DsubUnitOriginal As Decimal,
                                                ByVal DsubValueOriginal As Decimal,
                                                ByVal DSubGSTOriginal As Decimal,
                                                ByVal DSubUnitBase As Decimal,
                                                ByVal DsubValueBase As Decimal,
                                                ByVal DsubGSTBase As Decimal,
                                                ByVal DSubGstRate As Decimal,
                                                ByVal DsubTaxBase As Decimal,
                                                ByVal DVONumber As String,
                                                ByVal DSTAFFID As String,
                                                ByVal DEntryDate As Date,
                                                ByVal DLastAddEdit As Date,
                                                ByVal DLastAddEditstaff As String,
                                                ByVal DSoCode As Decimal,
                                                ByVal DCode As Decimal,
                                                Optional ByVal Calculatebackwards As Boolean = False, Optional ByVal isAR2IOSE As Boolean = False) As Boolean
        Return pSalesDetails_InsertRecords(DPreSetPrice, DVoucherNumber, DSequence, DSubCode, DLedgerCode, DSubLedgerCode, DSONUMBER, DRefType, DGst,
                                                 DGstRate, DExchangeRate, DOriginalCurrency, DQuantity, DUnitMs, DUnitOriginal, DUnitBase, DDiscP, DTaxBase,
                                                 DGstOriginal, DGstBase,
                                                 DValueOriginal,
                                                 DValueBase,
                                                 DAppliedOriginal,
                                                 DAppliedBase,
                                                 DDescription,
                                                 DComments,
                                                 DGroupId,
                                                 DDetailID,
                                                 DGrpDetName,
                                                 DManualSlsCost,
                                                 DAvgCost,
                                                 DCostValue,
                                                 DTrCode,
                                                 DSubCat,
                                                 DMainRefCode,
                                                 DCOSTCODE,
                                                 DItemCode,
                                                 DClaimReten,
                                                 DDepartment,
                                                 DSubTaxCode,
                                                 DsubUnitOriginal,
                                                 DsubValueOriginal,
                                                 DSubGSTOriginal,
                                                 DSubUnitBase,
                                                 DsubValueBase,
                                                 DsubGSTBase,
                                                 DSubGstRate,
                                                 DsubTaxBase,
                                                 DVONumber,
                                                 DSTAFFID,
                                                 DEntryDate,
                                                 DLastAddEdit,
                                                 DLastAddEditstaff,
                                                 DSoCode,
                                                 DCode,
                                                  Calculatebackwards,
                                                  isAR2IOSE, 0)
    End Function

    'for pSalesDetails_InsertRecords use
    Public Function pSalesDetails_InsertRecords(ByVal DPreSetPrice As Decimal,
                                                ByVal DVoucherNumber As String,
                                                ByVal DSequence As String,
                                                ByVal DSubCode As String,
                                                ByVal DLedgerCode As String,
                                                ByVal DSubLedgerCode As String,
                                                ByVal DSONUMBER As String,
                                                ByVal DRefType As String,
                                                ByVal DGst As String,
                                                ByVal DGstRate As Decimal,
                                                ByVal DExchangeRate As Decimal,
                                                ByVal DOriginalCurrency As String,
                                                ByVal DQuantity As Decimal,
                                                ByVal DUnitMs As String,
                                                ByVal DUnitOriginal As Decimal,
                                                ByVal DUnitBase As Decimal,
                                                ByVal DDiscP As Decimal,
                                                ByVal DTaxBase As Decimal,
                                                ByVal DGstOriginal As Decimal,
                                                ByVal DGstBase As Decimal,
                                                ByVal DValueOriginal As Decimal,
                                                ByVal DValueBase As Decimal,
                                                ByVal DAppliedOriginal As Decimal,
                                                ByVal DAppliedBase As Decimal,
                                                ByVal DDescription As String,
                                                ByVal DComments As String,
                                                ByVal DGroupId As String,
                                                ByVal DDetailID As String,
                                                ByVal DGrpDetName As String,
                                                ByVal DManualSlsCost As String,
                                                ByVal DAvgCost As Decimal,
                                                ByVal DCostValue As Decimal,
                                                ByVal DTrCode As String,
                                                ByVal DSubCat As String,
                                                ByVal DMainRefCode As String,
                                                ByVal DCOSTCODE As String,
                                                ByVal DItemCode As String,
                                                ByVal DClaimReten As String,
                                                ByVal DDepartment As String,
                                                ByVal DSubTaxCode As String,
                                                ByVal DsubUnitOriginal As Decimal,
                                                ByVal DsubValueOriginal As Decimal,
                                                ByVal DSubGSTOriginal As Decimal,
                                                ByVal DSubUnitBase As Decimal,
                                                ByVal DsubValueBase As Decimal,
                                                ByVal DsubGSTBase As Decimal,
                                                ByVal DSubGstRate As Decimal,
                                                ByVal DsubTaxBase As Decimal,
                                                ByVal DVONumber As String,
                                                ByVal DSTAFFID As String,
                                                ByVal DEntryDate As Date,
                                                ByVal DLastAddEdit As Date,
                                                ByVal DLastAddEditstaff As String,
                                                ByVal DSoCode As Decimal,
                                                ByVal DCode As Decimal,
                                                ByVal Calculatebackwards As Boolean,
                                                ByVal isAR2IOSE As Boolean,
                                                ByVal DMargin As Decimal) As Boolean
        pSalesDetails_InsertRecords = False

        If DVoucherNumber = "" Then Exit Function

        Dim conn As New SqlConnection(vpConnStr)

        Try
            Dim strSql As String = " UPDATE m02SalesDet SET " &
                                    " PreSetPrice = @txtPreSetPrice, " &
                                    " VoucherNumber =@txtDVoucherNumber, " &
                                    " Sequence =@txtDSequence," &
                                    " SubCode=@txtDSubCode," &
                                    " LedgerCode=@txtDLedgerCode , " &
                                    " SubLedgerCode=@txtDSubLedgerCode , " &
                                    " SONUMBER=@txtDSONUMBER , " &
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
                                    " GroupId=@txtDGroupId ," &
                                    " DetailID=@txtDDetailID ," &
                                    " GrpDetName=@txtDGrpDetName ," &
                                    " ManualSlsCost=@setDManualSlsCost  ," &
                                    " AvgCost =@txtDAvgCost  ," &
                                    " CostValue =@txtDCostValue  ," &
                                    " TrCode =@setDTrCode  ," &
                                    " SubCat =@setDSubCat  ," &
                                    " MainRefCode =@setDMainRefCode  ," &
                                    " CostCode =@txtDCOSTCODE  ," &
                                    " ItemCode =@txtDItemCode  ," &
                                    " ClaimReten =@setDClaimReten  ," &
                                    " Department =@setDDepartment  ," &
                                    " SubTaxCode =@setSubTaxCode  ," &
                                    " subUnitOriginal =@setDsubUnitOriginal  ," &
                                    " subValueOriginal =@setDsubValueOriginal  ," &
                                    " SubGSTOriginal  =@setDSubGSTOriginal   ," &
                                    " SubUnitBase  =@setDSubUnitBase   ," &
                                    " subValueBase  =@setDsubValueBase   ," &
                                    " subGSTBase  =@setDsubGSTBase   ," &
                                    " SubGstRate  =@setDSubGstRate   ," &
                                    " subTaxBase  =@setDsubTaxBase   ," &
                                    " VONumber  =@setDVONumber , " &
                                    " Margin =@setDMargin , " &
                                    " STAFFID=@vSTAFFID," &
                                    " EntryDate=@vEntryDate," &
                                    " LastAddEdit=@vLastAddEdit," &
                                    " LastAddEditstaff=@vLastAddEditstaff," &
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
                                    " SoCode=@setSoCode  " &
                                    " WHERE Code =@Code "

            ' Establish Connection
            conn.Open()

            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            Dim dsLength As New DataSet
            dsLength = pGetTableFields("m02SalesDet", vpConnStr)

            ' Add Parameters
            cmdSql.Parameters.Add(New SqlParameter("@txtPreSetPrice", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGstRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDExchangeRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDQuantity", SqlDbType.Decimal))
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
            cmdSql.Parameters.Add(New SqlParameter("@txtDAvgCost", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDCostValue", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setDsubUnitOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setDsubValueOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setDSubGSTOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setDSubUnitBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setDsubValueBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setDsubGSTBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setDSubGstRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setDsubTaxBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vEntryDate", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@vLastAddEdit", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@setSoCode", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setDMargin", SqlDbType.Decimal))



            cmdSql.Parameters.Add(New SqlParameter("@txtDVoucherNumber", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSequence", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSONUMBER", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDRefType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGst", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDOriginalCurrency", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDUnitMs", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDDescription", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDComments", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGroupId", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDDetailID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGrpDetName", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDManualSlsCost", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDTrCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDSubCat", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDMainRefCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDCOSTCODE", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDItemCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDClaimReten", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDDepartment", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setSubTaxCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDVONumber", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vSTAFFID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vLastAddEditstaff", SqlDbType.NVarChar))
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
            cmdSql.Parameters("@txtDVoucherNumber").Value = Strings.Left(DVoucherNumber, pGetFieldLength(dsLength, "VoucherNumber"))
            Dim DsHeader As New DataSet
            DsHeader = cls00Connection.getDataSet("select * from m02sales where vouchernumber='" & cls00Regional.String_Filter(DVoucherNumber) & "'")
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
            cmdSql.Parameters("@txtDSequence").Value = Strings.Left(DSequence, pGetFieldLength(dsLength, "Sequence"))
            cmdSql.Parameters("@txtDSubCode").Value = Strings.Left(DSubCode, pGetFieldLength(dsLength, "SubCode"))
            cmdSql.Parameters("@txtDLedgerCode").Value = Strings.Left(DLedgerCode, pGetFieldLength(dsLength, "LedgerCode"))
            cmdSql.Parameters("@txtDSubLedgerCode").Value = Strings.Left(DSubLedgerCode, pGetFieldLength(dsLength, "SubLedgerCode"))
            cmdSql.Parameters("@txtDSONUMBER").Value = Strings.Left(DSONUMBER, pGetFieldLength(dsLength, "SONUMBER"))
            cmdSql.Parameters("@txtDRefType").Value = Strings.Left(DRefType, pGetFieldLength(dsLength, "RefType"))

            If DExchangeRate = 0 Then
                DExchangeRate = Val(DsHeader.Tables(0).Rows(0)!ExchangeRate & "")
            End If
            If DExchangeRate = 0 Then
                DExchangeRate = 1
            End If
            If DGst = "" Then
                If vppGstRegNos = "" Then
                    DGst = "NA"
                ElseIf DsHeader.Tables(0).Rows(0)!Gst.ToString <> "" Then
                    DGst = DsHeader.Tables(0).Rows(0)!Gst.ToString
                    DGstRate = Val(DsHeader.Tables(0).Rows(0)!GstRate & "")
                    If DGst = "SR" And DGstRate = 0 Then
                        DSubGstRate = cls00GST.m02Period_GstRate(DsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString)
                        If DGstRate = 0 Then
                            DGstRate = vppGstSrRate
                        End If
                        DSubTaxCode = cls00GST.m02Period_GstSubTaxCode(DsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString)
                    End If
                End If
            Else
                DGstRate = cls00GST.Gst_Rate(DGst)
            End If
            If DQuantity = 0 Then
                DQuantity = 1
            End If
            If isAR2IOSE = True Then
                DGstOriginal = 0
                DGstBase = 0
            End If
            If Calculatebackwards = False Then
                'Calculate amount Function
                Dim boolGstInclusive As Boolean = False
                boolGstInclusive = DsHeader.Tables(0).Rows(0)!GstInclusive.ToString
                If boolGstInclusive = True Then
                    DUnitBase = cls00Regional.Number_Round(Val(DExchangeRate) * Val(DUnitOriginal), 4)
                    DAppliedOriginal = cls00Regional.Number_Round(Val(DQuantity) * Val(DUnitOriginal) * (100 - Val(DDiscP)) / 100, 2)
                    DAppliedBase = cls00Regional.Number_Round(Val(DQuantity) * Val(DUnitBase) * (100 - Val(DDiscP)) / 100, 2)

                    DValueOriginal = Val(DAppliedOriginal) - Val(DGstOriginal)
                    DValueBase = Val(DAppliedBase) - Val(DGstBase)
                    DTaxBase = Val(DValueBase)
                Else
                    DUnitBase = cls00Regional.Number_Round(Val(DExchangeRate) * Val(DUnitOriginal), 4)
                    DValueOriginal = cls00Regional.Number_Round(Val(DQuantity) * Val(DUnitOriginal) * (100 - Val(DDiscP)) / 100, 2)
                    If DMainRefCode.Trim <> "" Then
                        Using ds = cls00Connection.getDataSet("Select B.* from m19VehLabourPart A left join m19QuoteDet B on A.RefSqlCode=B.Code where A.Code=" & DMainRefCode)
                            If RowCount(ds) > 0 Then
                                Dim diff = Math.Abs(DValueOriginal - Format2Value(GetDsValue(ds, "NettValue")))
                                If diff < 0.1 Then
                                    DValueOriginal = Format2Value(GetDsValue(ds, "NettValue"))
                                End If
                            End If
                        End Using
                    End If
                    DValueBase = cls00Regional.Number_Round(Val(DExchangeRate) * Val(DValueOriginal), 4)
                    DTaxBase = Val(DValueBase)

                    DAppliedOriginal = Val(DValueOriginal) + Val(DGstOriginal)
                    DAppliedBase = Val(DValueBase) + Val(DGstBase)
                End If
            End If

            cmdSql.Parameters("@txtDGst").Value = Strings.Left(DGst, pGetFieldLength(dsLength, "Gst"))
            cmdSql.Parameters("@txtDGstRate").Value = DGstRate
            cmdSql.Parameters("@txtDExchangeRate").Value = DExchangeRate
            If DOriginalCurrency = "" Then
                DOriginalCurrency = DsHeader.Tables(0).Rows(0)!Currency.ToString
            End If
            cmdSql.Parameters("@txtDOriginalCurrency").Value = Strings.Left(DOriginalCurrency, pGetFieldLength(dsLength, "Currency"))
            cmdSql.Parameters("@txtDQuantity").Value = DQuantity
            cmdSql.Parameters("@txtDUnitMs").Value = Strings.Left(DUnitMs, pGetFieldLength(dsLength, "UnitMs"))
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
            cmdSql.Parameters("@txtDDescription").Value = Strings.Left(DDescription, pGetFieldLength(dsLength, "Description"))
            cmdSql.Parameters("@txtDComments").Value = Strings.Left(DComments, pGetFieldLength(dsLength, "Comments"))
            cmdSql.Parameters("@txtDAvgCost").Value = DAvgCost
            cmdSql.Parameters("@txtDCostValue").Value = DCostValue
            cmdSql.Parameters("@setDMargin").Value = DMargin
            cmdSql.Parameters("@setDsubUnitOriginal").Value = DsubUnitOriginal
            cmdSql.Parameters("@setDsubValueOriginal").Value = DsubValueOriginal
            cmdSql.Parameters("@setDSubGSTOriginal").Value = DSubGSTOriginal
            cmdSql.Parameters("@setDSubUnitBase").Value = DSubUnitBase
            cmdSql.Parameters("@setDsubValueBase").Value = DsubValueBase
            cmdSql.Parameters("@setDsubGSTBase").Value = DsubGSTBase
            cmdSql.Parameters("@setDSubGstRate").Value = DSubGstRate
            cmdSql.Parameters("@setDsubTaxBase").Value = DsubTaxBase
            cmdSql.Parameters("@txtDGroupId").Value = Strings.Left(DGroupId, pGetFieldLength(dsLength, "GroupId"))
            cmdSql.Parameters("@txtDDetailID").Value = Strings.Left(DDetailID, pGetFieldLength(dsLength, "DetailID"))
            cmdSql.Parameters("@txtDGrpDetName").Value = Strings.Left(DGrpDetName, pGetFieldLength(dsLength, "GrpDetName"))
            cmdSql.Parameters("@txtPreSetPrice").Value = DPreSetPrice
            If DManualSlsCost = "" Then
                DManualSlsCost = "N"
            End If
            cmdSql.Parameters("@setDManualSlsCost").Value = Strings.Left(DManualSlsCost, pGetFieldLength(dsLength, "ManualSlsCost"))
            cmdSql.Parameters("@setDTrCode").Value = Strings.Left(DTrCode, pGetFieldLength(dsLength, "TrCode"))
            cmdSql.Parameters("@setDSubCat").Value = Strings.Left(DSubCat, pGetFieldLength(dsLength, "SubCat"))
            cmdSql.Parameters("@setDMainRefCode").Value = Strings.Left(DMainRefCode, pGetFieldLength(dsLength, "MainRefCode"))
            cmdSql.Parameters("@txtDCOSTCODE").Value = Strings.Left(DCOSTCODE, pGetFieldLength(dsLength, "COSTCODE"))
            cmdSql.Parameters("@txtDItemCode").Value = Strings.Left(DItemCode, pGetFieldLength(dsLength, "ItemCode"))
            cmdSql.Parameters("@setDClaimReten").Value = Strings.Left(DClaimReten, pGetFieldLength(dsLength, "ClaimReten"))
            If DDepartment = "" Then
                DDepartment = DsHeader.Tables(0).Rows(0)!Department.ToString()
            End If
            cmdSql.Parameters("@setDDepartment").Value = Strings.Left(DDepartment, pGetFieldLength(dsLength, "Department"))
            cmdSql.Parameters("@setSubTaxCode").Value = Strings.Left(DSubTaxCode, pGetFieldLength(dsLength, "SubTaxCode"))
            cmdSql.Parameters("@setDVONumber").Value = Strings.Left(DVONumber, pGetFieldLength(dsLength, "VONumber"))
            cmdSql.Parameters("@vSTAFFID").Value = Strings.Left(cls00Regional.Nothing_toString(vpStaffId), pGetFieldLength(dsLength, "STAFFID"))
            cmdSql.Parameters("@vEntryDate").Value = Now
            cmdSql.Parameters("@vLastAddEdit").Value = Now
            cmdSql.Parameters("@vLastAddEditstaff").Value = Strings.Left(cls00Regional.Nothing_toString(vpStaffId), pGetFieldLength(dsLength, "LastAddEditstaff"))
            cmdSql.Parameters("@setSoCode").Value = Val(DSoCode)
            cmdSql.Parameters("@Code").Value = DCode
            ' Execute Query
            cmdSql.ExecuteNonQuery()
            pSalesDetails_InsertRecords = True
        Catch ex As Exception
            MsgBox("<f02SalesEditDet.pSqlAddDetRecord> " & ex.Message)
        Finally
            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        End Try
    End Function

    Public Function pMaxSequence(ByVal pVoucherNumber As String) As Double
        Dim dsTemp As New DataSet
        pMaxSequence = 0

        Try
            dsTemp = cls00Connection.getDataSet("SELECT MAX(CAST(REPLACE(Sequence,'-','') AS DECIMAL(18,0))) as M " &
                "FROM m02SalesDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' ", vpConnStr)

            If dsTemp.Tables(0).Rows.Count > 0 Then
                pMaxSequence = Val(dsTemp.Tables(0).Rows(0)!M.ToString)
            Else
                pMaxSequence = 0
            End If
            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Private Sub UpdateSeviceRecordDet(ByVal pRecordNo As String, ByVal pVoucherNumber As String, ByVal pAction As String, ByVal pDocType As String)
        Try
            If pRecordNo = "" Then Exit Sub
            Dim tmpVoucherNumber As String = ""
            Select Case pAction
                Case "U"
                    tmpVoucherNumber = cls00Regional.String_Filter(Strings.Left(pVoucherNumber, 25))
            End Select

            Dim strSqlServiceDet As String = ""
            Select Case pDocType
                Case "ARIN"
                    strSqlServiceDet = "update m24ServiceRecordDet SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', " &
                        " BillingNo = '" & tmpVoucherNumber & "' WHERE RecordNo ='" & cls00Regional.String_Filter(pRecordNo) & "';"
                Case "ARCN"
                    strSqlServiceDet = "update m24ServiceRecordDet SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', " &
                        " BillingNo = '' WHERE RecordNo ='" & cls00Regional.String_Filter(pRecordNo) & "';"
                Case Else
                    strSqlServiceDet = "update m24ServiceRecordDet SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', " &
                        " BillingNo = '" & tmpVoucherNumber & "' WHERE RecordNo ='" & cls00Regional.String_Filter(pRecordNo) & "';"
            End Select

            cls00Connection.UpdateData(strSqlServiceDet)

            Dim dsDet As New DataSet
            dsDet = cls00Connection.getDataSet("select top 1 BillingNo from m24ServiceRecordDet where RecordNo='" & cls00Regional.String_Filter(pRecordNo) & "'")
            If RowCount(dsDet) > 0 Then
                Dim strSqlService As String = "UPDATE m24ServiceRecord SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "' "

                Select Case pDocType
                    Case "ARIN"
                        UpdateServiceRecordARIN(pRecordNo, pVoucherNumber, pAction)
                    Case "ARCN"
                        UpdateServiceRecordARCN(pRecordNo, pVoucherNumber, pAction)
                    Case Else
                        UpdateServiceRecordARIN(pRecordNo, pVoucherNumber, pAction)
                End Select

            End If
            dsDet.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Function UpdateServiceContract(ByVal pContractNo As String, ByVal pAction As String) As Boolean
        UpdateServiceContract = False
        Try
            If pContractNo.Length > 0 Then
                Dim strSql As String = "UPDATE m24Contract SET LastBillDate = B.SalesDate FROM m24Contract A LEFT OUTER JOIN " &
                    " (SELECT TOP 1 CostCode, SalesDate FROM m02Sales A JOIN m02SalesDet B ON (A.VoucherNumber = B.VoucherNumber) " &
                    " WHERE B.CostCode = '" & pContractNo & "' AND A.PostStatus='P' AND DocType = 'ARIN' ORDER BY A.SalesDate DESC) B " &
                    " ON (A.ContractNo = B.CostCode) WHERE ContractNo = '" & pContractNo & "';"
                cls00Connection.UpdateData(strSql)

                UpdateServiceContract = True
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Private Function UpdateServiceRecordARIN(ByVal pRecordNo As String, ByVal pVoucherNumber As String, ByVal pAction As String) As Boolean
        Try
            Dim strSqlService As String = "UPDATE m24ServiceRecord SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "' "

            Select Case pAction
                Case "U"
                    Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT TOP 1 B.VoucherNumber,B.ValueBase FROM m24ServiceRecord A LEFT OUTER JOIN m02SalesDet B ON(A.RecordNo = B.RefType AND A.ContractNo = B.CostCode AND B.SubCode = 'SERV') LEFT OUTER JOIN m02Sales C ON B.VoucherNumber=C.VoucherNumber " &
                                                                                   " WHERE RecordNo='" & cls00Regional.String_Filter(pRecordNo) & "' AND C.PostStatus='P' AND C.DocType = 'ARIN' ORDER BY C.LastAddEdit DESC ")

                    strSqlService = strSqlService & ", BillNo = '" & GetDsValue(dsTmp, "VoucherNumber") & "', BilledAmt = " & Format2Value(GetDsValue(dsTmp, "ValueBase")) & ",  BillYN = 'Y' "
                    strSqlService = strSqlService & " FROM m24ServiceRecord A LEFT OUTER JOIN m02SalesDet B ON(A.RecordNo = B.RefType AND A.ContractNo = B.CostCode AND B.SubCode = 'SERV') LEFT OUTER JOIN m02Sales C ON B.VoucherNumber=C.VoucherNumber AND C.DocType = 'ARIN' " &
                            " WHERE RecordNo='" & cls00Regional.String_Filter(pRecordNo) & "' AND C.PostStatus='P' "

                    dsTmp.Clear()
                    dsTmp.Dispose()
                Case "R"
                    strSqlService = strSqlService & ", BillNo = '', BilledAmt = 0, BillYN = 'N' "
                    strSqlService = strSqlService & " FROM m24ServiceRecord A LEFT OUTER JOIN m02SalesDet B ON(A.RecordNo = B.RefType AND A.ContractNo = B.CostCode AND B.SubCode = 'SERV') LEFT OUTER JOIN m02Sales C ON B.VoucherNumber=C.VoucherNumber " &
                            " WHERE RecordNo='" & cls00Regional.String_Filter(pRecordNo) & "' "
            End Select
            cls00Connection.UpdateData(strSqlService)

            UpdateServiceRecordARIN = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Private Function UpdateServiceRecordARCN(ByVal pRecordNo As String, ByVal pVoucherNumber As String, ByVal pAction As String) As Boolean
        Try
            Dim strSqlService As String = "UPDATE m24ServiceRecord SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "' "

            Select Case pAction
                Case "U"
                    Dim strSqlSalesDet As String = "Update m02SalesDet set SourceRef=(select BillNo from m24serviceRecord where recordNo='" & pRecordNo & "') where Vouchernumber= '" & pVoucherNumber & "' and RefType='" & pRecordNo & "'"
                    cls00Connection.UpdateData(strSqlSalesDet)

                    strSqlService = strSqlService & ", BillNo = '', BilledAmt = 0, BillYN = 'N' "
                    strSqlService = strSqlService & " FROM m24ServiceRecord A LEFT OUTER JOIN m02SalesDet B ON(A.RecordNo = B.RefType AND A.ContractNo = B.CostCode AND B.SubCode = 'SERV') LEFT OUTER JOIN m02Sales C ON B.VoucherNumber=C.VoucherNumber " &
                                    " WHERE RecordNo='" & cls00Regional.String_Filter(pRecordNo) & "' "

                    cls00Connection.UpdateData(strSqlService)
                Case "R"
                    Dim dsTmp = cls00Connection.getDataSet("select VoucherNumber,RefType,sum(A.ValueBase) as ValueBase from m02salesDet A left outer join (Select SourceRef from m02salesDet where VoucherNumber='" & pVoucherNumber & "' and RefType='" & cls00Regional.String_Filter(pRecordNo) & "') B on A.VoucherNumber=B.SourceRef where RefType='" & pRecordNo & "' Group by RefType,VoucherNumber ")
                    If RowCount(dsTmp) > 0 Then

                        strSqlService = strSqlService & ", BillNo = '" & GetDsValue(dsTmp, "VoucherNumber") & "',BilledAmt = " & GetDsValue(dsTmp, "ValueBase") & ", BillYN = 'Y' "
                        strSqlService = strSqlService & " FROM m24ServiceRecord A LEFT OUTER JOIN m02SalesDet B ON(A.RecordNo = B.RefType AND A.ContractNo = B.CostCode AND B.SubCode = 'SERV') LEFT OUTER JOIN m02Sales C ON B.VoucherNumber=C.VoucherNumber " &
                                            " WHERE RecordNo='" & cls00Regional.String_Filter(pRecordNo) & "' "
                        cls00Connection.UpdateData(strSqlService)
                    End If
                    dsTmp.Dispose()
            End Select

            UpdateServiceRecordARCN = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Sub m02AR34_PeriodProcess(ByVal pContactType As String, ByVal pCustCode As String,
    ByVal pCalPeriod As String, ByVal pDateFrom As String, Optional ByVal pMonthType As Integer = 0, Optional ByVal pCalPeriod2 As String = "", Optional ByVal pYear As String = "", Optional ByVal pCNAsReceipt As Boolean = True)

        If pCalPeriod2 <= pCalPeriod Then pCalPeriod2 = pCalPeriod

        Try
            Dim strSqlRear As String, strSql As String
            strSqlRear = "WHERE ContactType LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " _
                 & "AND CustCode = '" & cls00Regional.String_Filter(pCustCode) & "' "

            cls00Connection.UpdateData("DELETE FROM m02AR29 " & strSqlRear, vpConnStr)

            ' Insert Sales <= the Period 
            cls00Connection.UpdateData("INSERT INTO m02AR29(VoucherDate,Type,VoucherNumber,DebitO,CreditO,BalanceO,DebitBaseO,CreditBaseO,BalanceBaseO," &
                "ContactType,CustCode,CalPeriod,Comments,ReferenceYour,Currency) " &
                "SELECT SalesDate,DocType,VoucherNumber,ValueOriginal+GstOriginal,0,0,ValueBase+GstBase,0,0," &
                "ContactType,CustCode,CalendarPeriod,Comments,ReferenceYour,Currency " &
                "FROM m02Sales WHERE PostStatus='P' AND ContactType LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " &
                "AND CustCode LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " &
                "AND CalendarPeriod <= '" & pCalPeriod2 & "' " &
                "AND DocType <> 'RECV' AND DocType <> 'PAYV' AND DocType <> 'JRNV' ", vpConnStr)

            ' Insert Receipts Details <= the Period, Group By vouchernumber 
            cls00Connection.UpdateData("INSERT INTO m02AR29(VoucherDate,Type,VoucherNumber,DebitO,CreditO,BalanceO,DebitBaseO,CreditBaseO,BalanceBaseO," &
                "ContactType,CustCode,CalPeriod,Comments,ReferenceYour,Currency) " &
                "SELECT MAX(A.ReceiptDate),'RECV',A.VoucherNumber,0,SUM(B.AppliedOriginal),0,0,SUM(B.AppliedBase),0," &
                "MAX(A.ContactTypeAcc),MAX(A.CustomerCodeAcc),MAX(A.CalendarPeriod),'',MAX(A.Cheque),'" & vppCurrBase & "'  " &
                "FROM m02Recv A, m02RecvDet B WHERE A.VoucherNumber = B.VoucherNumber AND A.PostStatus='P' " &
                "AND A.ContactTypeAcc LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " &
                "AND A.CustomerCodeAcc LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " &
                "AND A.CalendarPeriod <= '" & pCalPeriod2 & "' " &
                "AND (B.SubCode = 'ARIN' OR B.SubCode = 'ARLD') " &
                "GROUP BY A.VoucherNumber ", vpConnStr)

            ' Insert Journal Details <= the Period, Group By vouchernumber 
            cls00Connection.UpdateData("INSERT INTO m02AR29(VoucherDate,Type,VoucherNumber,DebitO,CreditO,BalanceO,DebitBaseO,CreditBaseO,BalanceBaseO," &
                "ContactType,CustCode,CalPeriod,Comments,ReferenceYour,Currency) " &
                "SELECT MAX(A.JournalDate),'JRNV',MAX(A.VoucherNumber),0,SUM(B.CreditOriginal),0,0,SUM(B.CreditBase),0," &
                "MAX(B.ContactType),MAX(B.CustCode),MAX(CalendarPeriod),'','','" & vppCurrBase & "'  " &
                "FROM m02Jrnv A, m02JrnvDet B WHERE A.VoucherNumber=B.VoucherNumber AND A.PostStatus='P' " &
                "AND B.ContactType LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " &
                "AND B.CustCode LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " &
                "AND A.CalendarPeriod <= '" & pCalPeriod2 & "' " &
                "AND (B.Sub = 'ARIN' OR B.Sub = 'ARLD') " &
                "GROUP BY A.VoucherNumber ", vpConnStr)

            ' Update Type, Comments (Clear Comments if not ARCN)
            cls00Connection.UpdateData("UPDATE m02AR29 SET Comments = '' " & strSqlRear & " AND Type NOT IN ('ARCN', 'ARDN') ", vpConnStr)

            cls00Connection.UpdateData("UPDATE m02AR29 SET Type = 'SALES' " & strSqlRear & " AND (Type = 'ARIN' OR Type = 'ARSJ') ", vpConnStr)
            cls00Connection.UpdateData("UPDATE m02AR29 SET Type = 'CREDIT NOTE' " & strSqlRear & " AND Type = 'ARCN' ", vpConnStr)
            cls00Connection.UpdateData("UPDATE m02AR29 SET Type = 'DEBIT NOTE' " & strSqlRear & " AND Type = 'ARDN' ", vpConnStr)
            cls00Connection.UpdateData("UPDATE m02AR29 SET TYPE = 'RECEIPT' " & strSqlRear & " AND Type = 'RECV' ", vpConnStr)
            cls00Connection.UpdateData("UPDATE m02AR29 SET TYPE = 'JOURNAL' " & strSqlRear & " AND Type = 'JRNV' ", vpConnStr)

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
            cls00Connection.UpdateData("Update m02AR29 SET AccountDate = VoucherDate " & strSqlRear, vpConnStr)

            Call m02AR34_GetAging_year(pContactType, pCustCode, pCalPeriod2)
            Call m02AR34_BringFoward_year(pContactType, pCustCode, pDateFrom)

            'Get Opening Balance amt
            strPeriodB4 = Left(pCalPeriod, 4) & Format(Val(Right(pCalPeriod, 2)) - 1, "00")
            strSql = "SELECT BalanceO FROM m02AR29 " & strSqlRear & "AND CalPeriod <= '" & strPeriodB4 & "' "

            ds02Temp = cls00Connection.getDataSet(strSql, vpConnStr)
            If ds02Temp.Tables(0).Rows.Count > 0 Then
                dblBalance = Val(ds02Temp.Tables(0).Rows(0)!BalanceO & "")
            End If

            strSql = "SELECT * FROM m02AR29 " & strSqlRear & "AND CalPeriod >= '" & pCalPeriod & "' " _
                  & "AND CalPeriod <= '" & pCalPeriod2 & "' ORDER BY VoucherDate, Type "
            ds02AR29 = cls00Connection.getDataSet(strSql, vpConnStr)

            If ds02AR29.Tables(0).Rows.Count > 0 Then
                dt02AR29 = ds02AR29.Tables(0)
                For Each dr02AR29 In dt02AR29.Rows
                    dblBalance = dblBalance + Val(dr02AR29!DEBITO & "") - Val(dr02AR29!CreditO & "")
                    strSql = "UPDATE m02AR29 SET BalanceO = " & Val(dblBalance) & " " _
                          & "WHERE VoucherNumber = '" & cls00Regional.String_Filter(dr02AR29!VoucherNumber & "") & "' " _
                          & "AND Code = " & dr02AR29!Code & " "
                    cls00Connection.UpdateData(strSql, vpConnStr)
                Next
            End If

            'Get Opening BalanceBase amt
            strPeriodB4Base = Left(pCalPeriod, 4) & Format(Val(Right(pCalPeriod, 2)) - 1, "00")
            strSql = "SELECT BalanceBaseO FROM m02AR29 " & strSqlRear & "AND CalPeriod <= '" & strPeriodB4Base & "' "

            ds02TempBase = cls00Connection.getDataSet(strSql, vpConnStr)
            If ds02TempBase.Tables(0).Rows.Count > 0 Then
                dblBalanceBase = Val(ds02TempBase.Tables(0).Rows(0)!BalanceBaseO & "")
            End If

            strSql = "SELECT * FROM m02AR29 " & strSqlRear & "AND CalPeriod >= '" & pCalPeriod & "' " _
                  & "AND CalPeriod <= '" & pCalPeriod2 & "' ORDER BY VoucherDate, Type, Code "
            ds02AR29Base = cls00Connection.getDataSet(strSql, vpConnStr)

            If ds02AR29Base.Tables(0).Rows.Count > 0 Then
                dt02AR29Base = ds02AR29Base.Tables(0)
                For Each dr02AR29Base In dt02AR29Base.Rows
                    dblBalanceBase = dblBalanceBase + Val(dr02AR29Base!DEBITBaseO & "") - Val(dr02AR29Base!CreditBaseO & "")
                    strSql = "UPDATE m02AR29 SET BalanceBaseO = " & Val(dblBalanceBase) _
                          & " WHERE VoucherNumber = '" & cls00Regional.String_Filter(dr02AR29Base!VoucherNumber & "") & "' " _
                          & "AND Code = " & dr02AR29Base!Code & " "
                    cls00Connection.UpdateData(strSql, vpConnStr)
                Next
            End If
        Catch ex As Exception
            MsgBox("<z02Sales.m02AR29_PeriodProcess> " & ex.Message)
        End Try
    End Sub

    Public Function m02AR37_PeriodProcess(ByVal pContactType As String, ByVal pCustCode As String, ByVal pCalPeriod As String, ByVal pCutOff As Boolean) As Boolean
        m02AR37_PeriodProcess = False
        Try
            Dim strSqlRear As String, strSql As String
            strSqlRear = "WHERE ContactType LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " _
                 & "AND CustCode = '" & cls00Regional.String_Filter(pCustCode) & "' AND EntryStaff = '" & cls00Regional.String_Filter(vpStaffId) & "' "

            cls00Connection.UpdateData("DELETE FROM m02AR29 WHERE ContactType LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " _
                 & "AND CustCode = '" & cls00Regional.String_Filter(pCustCode) & "' ", vpConnStr)

            If Not IsDate(pCalPeriod) Then
                m02AR37_InsertData(pContactType, pCustCode, pCalPeriod)
            Else
                m02AR37_InsertData_AsPerToday(pContactType, pCustCode, pCalPeriod)
            End If

            ' Update Type, Comments (Clear Comments if not ARCN)
            cls00Connection.UpdateData("UPDATE m02AR29 SET DocType = '1' " & strSqlRear & " ", vpConnStr)

            cls00Connection.UpdateData("UPDATE m02AR29 SET Comments = '' " & strSqlRear & " AND Type NOT IN ('ARDN') ", vpConnStr)

            cls00Connection.UpdateData("UPDATE m02AR29 SET Type = 'SALES' " & strSqlRear & " AND (Type = 'ARIN' OR Type = 'ARSJ') ", vpConnStr)
            cls00Connection.UpdateData("UPDATE m02AR29 SET Type = 'CREDIT NOTE' " & strSqlRear & " AND Type = 'ARCN' ", vpConnStr)
            cls00Connection.UpdateData("UPDATE m02AR29 SET Type = 'DEBIT NOTE' " & strSqlRear & " AND Type = 'ARDN' ", vpConnStr)
            cls00Connection.UpdateData("UPDATE m02AR29 SET TYPE = 'RECEIPT' " & strSqlRear & " AND Type = 'RECV' ", vpConnStr)
            cls00Connection.UpdateData("UPDATE m02AR29 SET TYPE = 'JOURNAL' " & strSqlRear & " AND Type = 'JRNV' ", vpConnStr)

            cls00Connection.UpdateData("UPDATE m02AR29 SET TYPE = 'DISC' " & strSqlRear & " AND Type = 'ARDC' ", vpConnStr)

            ' Update Account Date Based On Sales Inv's SalesDate
            ' Copy Over
            cls00Connection.UpdateData("Update m02AR29 SET AccountDate = VoucherDate " & strSqlRear, vpConnStr)

            If Not IsDate(pCalPeriod) Then
                m02AR34_GetAging_year(pContactType, pCustCode, pCalPeriod)
            Else
                m02AR34_GetAging_year_AsPerToday(pContactType, pCustCode, pCalPeriod)
            End If

            ' Get the Opening and the Outstanding amount for Open Ledger
            ' Initially, get the Aging then calculate the Balance of the each Doc for the period
            ' selected for printing
            ' Compute the BalanceO Based on Date,Type,Code
            Dim ds02AR29 As DataSet = Nothing, dt02AR29 As DataTable = Nothing, dr02AR29 As DataRow = Nothing
            Dim ds02Temp As DataSet = Nothing, dblBalance As Double,
                strPeriodB4 As String

            Dim ds02AR29Base As DataSet = Nothing, dt02AR29Base As DataTable = Nothing, dr02AR29Base As DataRow = Nothing
            Dim ds02TempBase As DataSet = Nothing, dblBalanceBase As Double,
                strPeriodB4Base As String

            If pCutOff Then
                Dim sql = "Insert Into m02AR29 (Type , VoucherNumber , ContactType ,  CustCode  ,BalanceO , BalanceBaseO , 
                                                EntryStaff) 
                           Select 'BF' , 'BRING FORWARD' ,'" & pContactType & "' , '" & pCustCode & "' ,
                           (
                                Select SUM(total) From (
                                    Select isNULL( SUM(isnull( DebitO , 0)  -isnull( CreditO , 0) ) , 0 ) total 
                                                  from m02AR29 " & strSqlRear & " and refDoc in ( 
                                           Select VoucherNumber from m02Ar29 " & strSqlRear & "
                                                  and Type = 'SALES'   )   and CalPeriod < '" & pCalPeriod & "' 
                                           Group By refDoc having Count(1) > 1 
                                    Union All
                                    Select isNULL( SUM(isnull( DebitO , 0)  -isnull( CreditO , 0) ) , 0 ) total
                                                  from m02AR29 " & strSqlRear & " and  refDoc in ( 
                                           Select VoucherNumber from m02Ar29 " & strSqlRear & " 
									       and CalPeriod < '" & pCalPeriod & "' and Type = 'CREDIT NOTE')
							   ) As A
                           ) , 
                           (
                                Select SUM(total) From (
                                    Select isNULL( SUM(isnull( DebitBaseO , 0)  -isnull( CreditBaseO , 0) ) , 0 ) total 
                                           from m02AR29 " & strSqlRear & " and  refDoc in ( 
                                           Select VoucherNumber from m02Ar29 " & strSqlRear & "
                                                  and Type = 'SALES'  )      and CalPeriod < '" & pCalPeriod & "' 
                                           Group By refDoc having Count(1) > 1 
                                    Union All
                                    Select isNULL( SUM(isnull( DebitBaseO , 0)  -isnull( CreditBaseO , 0) ) , 0 ) total 
                                                  from m02AR29 " & strSqlRear & " and  refDoc in ( 
                                           Select VoucherNumber from m02Ar29 " & strSqlRear & " 
									       and CalPeriod < '" & pCalPeriod & "' and Type = 'CREDIT NOTE')
							   )  As A
                           )  ,
                           '" & vpStaffId & "'"

                cls00Connection.UpdateData(sql)


                ''Sales < Print Period  Having Receipt 
                sql = " Delete From m02Ar29 " & strSqlRear & " and RefDoc in (
                               Select refDoc from m02AR29  " & strSqlRear & " and refDoc in ( 
                                    Select VoucherNumber from m02Ar29  " & strSqlRear & " 
                                           and  Type = 'SALES'  )     and CalPeriod <  '" & pCalPeriod & "' 
                                    Group By refDoc having Count(1) > 1  )"
                cls00Connection.UpdateData(sql)

                ''Credit Note < Print Period 
                sql = " Delete From m02Ar29 " & strSqlRear & " and RefDoc in ( Select VoucherNumber from m02Ar29 " & strSqlRear & " and Type = 'CREDIT NOTE' )       
                                                               and CalPeriod < '" & pCalPeriod & "' "

                cls00Connection.UpdateData(sql)



                strSql = "SELECT BalanceO FROM m02AR29 " & strSqlRear & " AND  Type = 'BF'  "

                ds02Temp = cls00Connection.getDataSet(strSql, vpConnStr)
                If ds02Temp.Tables(0).Rows.Count > 0 Then
                    dblBalance = Val(ds02Temp.Tables(0).Rows(0)!BalanceO & "")
                End If



                strSql = "SELECT * FROM m02AR29 " & strSqlRear & " and  Type <> 'BF' ORDER BY   code "
                ds02AR29 = cls00Connection.getDataSet(strSql, vpConnStr)

            Else
                'Get Opening Balance amt
                If Not IsDate(pCalPeriod) Then
                    strPeriodB4 = Left(pCalPeriod, 4) & Format(Val(Right(pCalPeriod, 2)) - 1, "00")
                Else
                    strPeriodB4 = Format(pCalPeriod, "yyyyMM")
                End If
                strSql = "SELECT BalanceO FROM m02AR29 " & strSqlRear & "AND CalPeriod <= '" & strPeriodB4 & "' "

                ds02Temp = cls00Connection.getDataSet(strSql, vpConnStr)
                If ds02Temp.Tables(0).Rows.Count > 0 Then
                    dblBalance = Val(ds02Temp.Tables(0).Rows(0)!BalanceO & "")
                End If

                strSql = "SELECT * FROM m02AR29 " & strSqlRear & " ORDER BY code "
                ds02AR29 = cls00Connection.getDataSet(strSql, vpConnStr)
            End If


            'strSql = "SELECT * FROM m02AR29 " & strSqlRear & " ORDER BY code "
            'ds02AR29 = cls00Connection.getDataSet(strSql, vpConnStr)

            If ds02AR29.Tables(0).Rows.Count > 0 Then
                dt02AR29 = ds02AR29.Tables(0)
                Dim DTPERIOD As String = ""
                For Each dr02AR29 In dt02AR29.Rows
                    DTPERIOD = Year(CDate(dr02AR29!VoucherDate)) & Month(CDate(dr02AR29!VoucherDate))

                    dblBalance = dblBalance + Format2Value(dr02AR29!DEBITO & "") - Format2Value(dr02AR29!CreditO & "")

                    If Format2Num(dblBalance, 2) = 0 And DTPERIOD < pCalPeriod Then
                        strSql = " Delete From m02AR29 Where Code <= " & dr02AR29!Code & " and CustCode = '" & dr02AR29!CustCode & "'"


                        If pCutOff Then
                            cls00Connection.UpdateData(" Delete From m02AR29 " & strSqlRear & " and Type = 'BF' ", vpConnStr)
                        End If
                    Else

                        strSql = "UPDATE m02AR29 SET BalanceO = " & Val(dblBalance) & " " _
                        & "WHERE VoucherNumber = '" & cls00Regional.String_Filter(dr02AR29!VoucherNumber & "") & "' " _
                        & "AND Code = " & dr02AR29!Code & " "
                    End If

                    cls00Connection.UpdateData(strSql, vpConnStr)
                Next
            End If


            If pCutOff Then
                strSql = "SELECT BalanceBaseO FROM m02AR29 " & strSqlRear & " AND  Type = 'BF'  "

                ds02TempBase = cls00Connection.getDataSet(strSql, vpConnStr)
                If ds02TempBase.Tables(0).Rows.Count > 0 Then
                    dblBalanceBase = Val(ds02TempBase.Tables(0).Rows(0)!BalanceBaseO & "")
                End If



                strSql = "SELECT * FROM m02AR29 " & strSqlRear & " and  Type <> 'BF' ORDER BY   code "
                ds02AR29Base = cls00Connection.getDataSet(strSql, vpConnStr)

            Else
                'Get Opening BalanceBase amt
                If Not IsDate(pCalPeriod) Then
                    strPeriodB4Base = Left(pCalPeriod, 4) & Format(Val(Right(pCalPeriod, 2)) - 1, "00")
                Else
                    strPeriodB4Base = Format(pCalPeriod, "yyyyMM")
                End If
                strSql = "SELECT BalanceBaseO FROM m02AR29 " & strSqlRear & "AND CalPeriod <= '" & strPeriodB4Base & "' "

                ds02TempBase = cls00Connection.getDataSet(strSql, vpConnStr)
                If ds02TempBase.Tables(0).Rows.Count > 0 Then
                    dblBalanceBase = Val(ds02TempBase.Tables(0).Rows(0)!BalanceBaseO & "")
                End If

                strSql = "SELECT * FROM m02AR29 " & strSqlRear & " ORDER BY code "
                ds02AR29Base = cls00Connection.getDataSet(strSql, vpConnStr)
            End If


            If ds02AR29Base.Tables(0).Rows.Count > 0 Then
                dt02AR29Base = ds02AR29Base.Tables(0)
                For Each dr02AR29Base In dt02AR29Base.Rows
                    dblBalanceBase = dblBalanceBase + Val(dr02AR29Base!DEBITBaseO & "") - Val(dr02AR29Base!CreditBaseO & "")
                    strSql = "UPDATE m02AR29 SET BalanceBaseO = " & Val(dblBalanceBase) _
                          & " WHERE VoucherNumber = '" & cls00Regional.String_Filter(dr02AR29Base!VoucherNumber & "") & "' " _
                          & "AND Code = " & dr02AR29Base!Code & " "
                    cls00Connection.UpdateData(strSql, vpConnStr)
                Next
            End If
            Dim strCheck = "select Code from m02AR29 where CustCode = '" & cls00Regional.String_Filter(pCustCode) & "' And CalPeriod ='" & pCalPeriod & "'"
            Using dsCurrPerNoTrans = cls00Connection.getDataSet(strCheck)
                If RowCount(dsCurrPerNoTrans) = 0 Then
                    strCheck = "Select top 1 BalanceO From m02AR29 where CustCode = '" & cls00Regional.String_Filter(pCustCode) & "' And CalPeriod <'" & pCalPeriod & "' Order By Code desc"
                    Using dsLastTransBalance0 = cls00Connection.getDataSet(strCheck)
                        If RowCount(dsLastTransBalance0) > 0 Then
                            If Format2Value(GetDsValue(dsLastTransBalance0, "BalanceO")) = 0 Then
                                cls00Connection.UpdateData("delete from m02ar29 where CustCode = '" & cls00Regional.String_Filter(pCustCode) & "'", vpConnStr)
                            End If
                        End If
                    End Using
                End If
            End Using

            cls00Connection.UpdateData("UPDATE m02AR29 SET DocType = '0' " & strSqlRear & " and Type = 'BF'", vpConnStr)
            If pCutOff Then
                cls00Connection.UpdateData("Delete From m02AR29 " & strSqlRear & " and Type = 'BF' and 
                                             isnull( BalanceBaseO , 0) = 0 ", vpConnStr)

            End If

            m02AR37_PeriodProcess = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Private Function m02AR37_InsertData(ByVal pContactType As String, ByVal pCustCode As String, ByVal pCalPeriod As String) As Boolean
        m02AR37_InsertData = False
        Try
            Dim strSqlSales As String = "SELECT SalesDate AS VoucherDate, DocType AS Type, VoucherNumber, (ValueOriginal + GstOriginal) AS DebitO, AppliedBase AS Amount, 0.00 AS CreditO, 0.00 AS BalanceO, (ValueBase + GstBase) AS DebitBaseO, 0.00 AS CreditBaseO, 0.00 AS BalanceBaseO, " &
                "ContactType,CustCode,CalendarPeriod AS CalPeriod,Comments,ReferenceYour,Currency,VoucherNumber AS RefDoc, '" & cls00Regional.String_Filter(vpStaffId) & "' AS EntryStaff, SourceRef, Source " &
                "FROM m02Sales WHERE PostStatus='P' AND ContactType LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " &
                "AND CustCode LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " &
                "AND CalendarPeriod <= '" & pCalPeriod & "' " &
                "AND DocType IN('ARIN', 'ARDN','ARCN') AND Source<>'DEPR' ORDER BY SalesDate, CalendarPeriod, VoucherNumber"

            Dim dsSales As DataSet = cls00Connection.getDataSet(strSqlSales)

            For i = 0 To RowCount(dsSales) - 1
                'HANDLE FOR SOURCE = DEPO
                If GetDsValue(dsSales, "Source", i) = "DEPO" Then
                    Dim strSqlJrnv As String = "SELECT SUM(DebitBase-CreditBase) AS TotalBalanceBase,SUM(DebitOriginal-CreditOriginal) AS TotalBalanceOriginal FROM m02JrnvDet WHERE VoucherNumber " _
                          & " IN (SELECT VoucherNumber FROM m02JrnvDet WHERE RefType = '" & GetDsValue(dsSales, "VoucherNumber", i) & "' AND " _
                          & " VoucherNumber IN (SELECT VoucherNumber FROM m02Jrnv WHERE PostStatus = 'P' AND CalendarPeriod < '" & pCalPeriod & "')) " _
                          & " AND RefType <> '" & GetDsValue(dsSales, "VoucherNumber", i) & "' "
                    Dim dsJrnv As DataSet = cls00Connection.getDataSet(strSqlJrnv)

                    Dim tmpBalance As Decimal = Format2Value(GetDsValue(dsSales, "DebitBaseO", i))
                    Dim tmpBalanceOriginal As Decimal = Format2Value(GetDsValue(dsSales, "DebitO", i))

                    tmpBalance = tmpBalance - Format2Value(GetDsValue(dsJrnv, "TotalBalanceBase"))
                    tmpBalanceOriginal = tmpBalanceOriginal - Format2Value(GetDsValue(dsJrnv, "TotalBalanceOriginal"))

                    If tmpBalance <> 0 Then
                        Dim arrColumn() As String = {"VoucherDate", "Type", "VoucherNumber", "DebitO", "CreditO", "BalanceO", "DebitBaseO", "CreditBaseO", "BalanceBaseO", "ContactType", "CustCode", "CalPeriod", "Comments", "ReferenceYour", "Currency", "RefDoc", "EntryStaff", "Amount"}

                        Dim strColumn As String = String.Join(",", arrColumn)

                        Dim strSqlUpdate As String = "INSERT INTO m02AR29(" & strColumn & ") "

                        Dim strSalesValue As String = ""

                        If GetDsValue(dsSales, "Type", i).Equals("ARCN") Then
                            dsSales.Tables(0).Rows(i)!CreditO = -tmpBalanceOriginal
                            dsSales.Tables(0).Rows(i)!DebitO = 0.00

                            dsSales.Tables(0).Rows(i)!CreditBaseO = -tmpBalance
                            dsSales.Tables(0).Rows(i)!DebitBaseO = 0.00
                        End If

                        If GetDsValue(dsSales, "Source", i).Equals("DEPO") Then
                            dsSales.Tables(0).Rows(i)!VoucherNumber = GetDsValue(dsSales, "SourceRef", i)
                            dsSales.Tables(0).Rows(i)!Type = "RECV"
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
                    End If

                Else
                    'HANDLE FOR NORMAL CASE
                    Dim strSqlRecv As String = "SELECT DISTINCT A.ReceiptDate AS VoucherDate, 'RECV' AS Type, B.VoucherNumber, 0.00 AS DebitO, SUM(A.AppliedBase) AS Amount, SUM(B.ValueOriginal + B.GstOriginal) AS CreditO, 0.00 AS BalanceO, 0.00 AS DebitBaseO, SUM(B.ValueBase + B.GstBase) AS CreditBaseO, 0.00 AS BalanceBaseO, " _
                 & " A.ContactTypeAcc AS ContactType, A.CustomerCodeAcc AS CustCode, A.CalendarPeriod AS CalPeriod, '' AS Comments, A.Cheque AS ReferenceYour, '" & vppCurrBase & "' AS Currency, B.RefType AS RefDoc, '" & cls00Regional.String_Filter(vpStaffId) & "' AS EntryStaff, A.Code " _
                 & " FROM m02Recv A, m02RecvDet B WHERE 1 = 1 AND A.VoucherNumber = B.VoucherNumber AND A.PostStatus='P' AND SubCode IN('ARIN', 'ARLD') AND A.ContactTypeAcc Like '" & cls00Regional.String_Filter(pContactType) & "%' " _
                 & " AND A.CustomerCodeAcc LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " _
                 & " AND A.CalendarPeriod < '" & pCalPeriod & "' " & " AND RefType = '" & GetDsValue(dsSales, "VoucherNumber", i) & "' " _
                 & " GROUP BY B.RefType,A.ReceiptDate,B.VoucherNumber,A.ContactTypeAcc,A.CustomerCodeAcc,A.CalendarPeriod,A.Cheque, A.Code ORDER BY A.ReceiptDate, A.CalendarPeriod, B.VoucherNumber "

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
                                & " FROM m02Sales A, m02SalesDet B WHERE 1 = 1 AND A.VoucherNumber = B.VoucherNumber AND A.Source = 'REDC' AND A.PostStatus = 'P' AND DocType = 'ARDC' " _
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
                                & " FROM m02Sales A, m02SalesDet B WHERE 1 = 1 AND A.VoucherNumber = B.VoucherNumber AND A.Source = 'REDC' AND A.PostStatus = 'P' AND DocType = 'ARDC' " _
                                & " AND A.CalendarPeriod < '" & pCalPeriod & "' AND A.VoucherNumber = '" & GetDsValue(dsJrnv, "RefType", j) & "' and 
                                    B.MainRefCode = '" & GetDsValue(dsSales, "VoucherNumber", i) & "' " _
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

                        Dim strSqlUpdate As String = "INSERT INTO m02AR29(" & strColumn & ") "

                        Dim strSalesValue As String = ""

                        If GetDsValue(dsSales, "Type", i).Equals("ARCN") Then
                            dsSales.Tables(0).Rows(i)!CreditO = -dsSales.Tables(0).Rows(i)!DebitO
                            dsSales.Tables(0).Rows(i)!DebitO = 0.00

                            dsSales.Tables(0).Rows(i)!CreditBaseO = -dsSales.Tables(0).Rows(i)!DebitBaseO
                            dsSales.Tables(0).Rows(i)!DebitBaseO = 0.00
                        End If

                        If GetDsValue(dsSales, "Source", i).Equals("DEPO") Then
                            dsSales.Tables(0).Rows(i)!VoucherNumber = GetDsValue(dsSales, "SourceRef", i)
                            dsSales.Tables(0).Rows(i)!Type = "RECV"
                        End If
                        For Each column In arrColumn
                            Select Case column
                                Case arrColumn(0)
                                    strSalesValue = strSalesValue & " CONVERT(DATETIME, '" & GetDsValue(dsSales, column, i) & "',103),"
                                Case Else
                                    If column = "ReferenceYour" Then
                                        strSalesValue = strSalesValue & "'" & cls00Regional.String_Filter(Strings.Left(GetDsValue(dsSales, column, i), 25)) & "',"
                                    Else
                                        strSalesValue = strSalesValue & "'" & cls00Regional.String_Filter(GetDsValue(dsSales, column, i)) & "',"
                                    End If
                            End Select
                        Next
                        strSalesValue = strSalesValue.Substring(0, strSalesValue.Length - 1)

                        Dim strSqUpdatelSales As String = strSqlUpdate & " VALUES (" & strSalesValue & ")"

                        cls00Connection.UpdateData(strSqUpdatelSales)

                        m02AR37_InsertData_RECV(GetDsValue(dsSales, "Type", i), dsRecv, lsARDC, lsARCN, dsJrnv)

                        dsRecv.Dispose()
                        dsJrnv.Dispose()
                        lsARDC.Clear()
                        lsARCN.Clear()

                        strSqlRecv = "SELECT DISTINCT A.ReceiptDate AS VoucherDate, 'RECV' AS Type, B.VoucherNumber, 0.00 AS DebitO, SUM(A.AppliedBase) AS Amount, " _
                            & " SUM(B.ValueOriginal + B.GstOriginal) + ISNULL((SELECT ISNULL(SUM(ValueOriginal + GstOriginal),0) FROM m02RecvDet WHERE VoucherNumber=B.VoucherNumber AND SubCode='DEPU' AND ItemCode='" & GetDsValue(dsSales, "VoucherNumber", i) & "'),0) AS CreditO, " _
                            & " 0.00 AS BalanceO, 0.00 AS DebitBaseO, " _
                            & " SUM(B.ValueBase + B.GstBase) + ISNULL((SELECT ISNULL(SUM(ValueOriginal + GstOriginal),0) FROM m02RecvDet WHERE VoucherNumber=B.VoucherNumber AND SubCode='DEPU' AND ItemCode='" & GetDsValue(dsSales, "VoucherNumber", i) & "'),0) AS CreditBaseO, " _
                            & " 0.00 AS BalanceBaseO, " _
                            & " A.ContactTypeAcc AS ContactType, A.CustomerCodeAcc AS CustCode, A.CalendarPeriod AS CalPeriod, '' AS Comments, A.Cheque AS ReferenceYour, '" & vppCurrBase & "' AS Currency, B.RefType AS RefDoc, '" & cls00Regional.String_Filter(vpStaffId) & "' AS EntryStaff, A.Code " _
                            & " FROM m02Recv A, m02RecvDet B WHERE 1 = 1 AND A.VoucherNumber = B.VoucherNumber AND A.PostStatus='P' AND SubCode IN('ARIN', 'ARLD') AND A.ContactTypeAcc Like '" & cls00Regional.String_Filter(pContactType) & "%' " _
                            & " AND A.CustomerCodeAcc LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " _
                            & " AND A.CalendarPeriod = '" & pCalPeriod & "' " & " AND RefType = '" & GetDsValue(dsSales, "VoucherNumber", i) & "' " _
                            & " GROUP BY B.RefType,A.ReceiptDate,B.VoucherNumber,A.ContactTypeAcc,A.CustomerCodeAcc,A.CalendarPeriod,A.Cheque, A.Code ORDER BY A.ReceiptDate, A.CalendarPeriod, B.VoucherNumber "

                        dsRecv = cls00Connection.getDataSet(strSqlRecv)

                        If RowCount(dsRecv) > 0 Then
                            For j = 0 To RowCount(dsRecv) - 1
                                Dim strSqlARDC As String = "SELECT DISTINCT A.SalesDate AS VoucherDate, A.DocType AS Type, A.VoucherNumber, 0.00 AS DebitO, SUM(A.AppliedBase) AS Amount, -SUM(B.ValueOriginal + B.GstOriginal) AS CreditO, 0.00 AS BalanceO, 0.00 as DebitBaseO, -SUM(B.ValueBase + B.GstBase) AS CreditBaseO, 0.00 AS BalanceBaseO," _
                               & "A.ContactType,A.CustCode,A.CalendarPeriod AS CalPeriod,'' AS Comments,A.ReferenceYour,A.Currency,B.MainRefCode AS RefDoc, '" & cls00Regional.String_Filter(vpStaffId) & "' AS EntryStaff " _
                               & " FROM m02Sales A, m02SalesDet B WHERE 1 = 1 AND A.VoucherNumber = B.VoucherNumber AND A.Source = 'REDC' AND A.PostStatus = 'P' AND DocType = 'ARDC' " _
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
                                    & " FROM m02Sales A, m02SalesDet B WHERE 1 = 1 AND A.VoucherNumber = B.VoucherNumber AND A.Source = 'REDC' AND A.PostStatus = 'P' AND DocType = 'ARDC' " _
                                    & " AND A.CalendarPeriod <= '" & pCalPeriod & "' AND A.VoucherNumber = '" & GetDsValue(dsJrnv, "RefType", j) & "'
                                        and B.MainRefCode = '" & GetDsValue(dsSales, "VoucherNumber", i) & "' " _
                                    & "GROUP BY A.SalesDate, A.DocType, A.VoucherNumber, A.ContactType,A.CustCode,A.CalendarPeriod,A.ReferenceYour,A.Currency,B.MainRefCode " _
                                    & "ORDER BY A.SalesDate, A.CalendarPeriod, A.VoucherNumber"

                                Dim dsARDC As DataSet = cls00Connection.getDataSet(strSqlARDC)
                                lsARDC.Add(dsARDC)

                            Next

                        End If

                        m02AR37_InsertData_RECV(GetDsValue(dsSales, "Type", i), dsRecv, lsARDC, lsARCN, dsJrnv)
                    End If
                End If
            Next

            m02AR37_InsertData = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Private Function m02AR37_InsertData_AsPerToday(ByVal pContactType As String, ByVal pCustCode As String, ByVal pCalPeriod As String) As Boolean
        m02AR37_InsertData_AsPerToday = False
        Try
            Dim strSqlSales As String = "SELECT SalesDate AS VoucherDate, DocType AS Type, VoucherNumber, (ValueOriginal + GstOriginal) AS DebitO, AppliedBase AS Amount, 0.00 AS CreditO, 0.00 AS BalanceO, (ValueBase + GstBase) AS DebitBaseO, 0.00 AS CreditBaseO, 0.00 AS BalanceBaseO, " &
                "ContactType,CustCode,CalendarPeriod AS CalPeriod,Comments,ReferenceYour,Currency,VoucherNumber AS RefDoc, '" & cls00Regional.String_Filter(vpStaffId) & "' AS EntryStaff " &
                "FROM m02Sales WHERE PostStatus='P' AND ContactType LIKE '" & cls00Regional.String_Filter(pContactType) & "%' " &
                "AND CustCode LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " &
                "AND SalesDate <= convert(date,'" & pCalPeriod & "',103) " &
                "AND DocType IN('ARIN', 'ARDN','ARCN') ORDER BY SalesDate, CalendarPeriod, VoucherNumber"

            Dim dsSales As DataSet = cls00Connection.getDataSet(strSqlSales)

            For i = 0 To RowCount(dsSales) - 1
                Dim strSqlRecv As String = "SELECT DISTINCT A.ReceiptDate AS VoucherDate, 'RECV' AS Type, B.VoucherNumber, 0.00 AS DebitO, SUM(A.AppliedBase) AS Amount, SUM(B.ValueOriginal + B.GstOriginal) AS CreditO, 0.00 AS BalanceO, 0.00 AS DebitBaseO, SUM(B.ValueBase + B.GstBase) AS CreditBaseO, 0.00 AS BalanceBaseO, " _
                    & " A.ContactTypeAcc AS ContactType, A.CustomerCodeAcc AS CustCode, A.CalendarPeriod AS CalPeriod, '' AS Comments, A.Cheque AS ReferenceYour, '" & vppCurrBase & "' AS Currency, B.RefType AS RefDoc, '" & cls00Regional.String_Filter(vpStaffId) & "' AS EntryStaff, A.Code " _
                    & " FROM m02Recv A, m02RecvDet B WHERE 1 = 1 AND A.VoucherNumber = B.VoucherNumber AND A.PostStatus='P' AND SubCode IN('ARIN', 'ARLD') AND A.ContactTypeAcc Like '" & cls00Regional.String_Filter(pContactType) & "%' " _
                    & " AND A.CustomerCodeAcc LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " _
                    & " AND A.ReceiptDate < convert(date,'" & pCalPeriod & "',103) " & " AND RefType = '" & GetDsValue(dsSales, "VoucherNumber", i) & "' " _
                    & " GROUP BY B.RefType,A.ReceiptDate,B.VoucherNumber,A.ContactTypeAcc,A.CustomerCodeAcc,A.CalendarPeriod,A.Cheque, A.Code ORDER BY A.ReceiptDate, A.CalendarPeriod, B.VoucherNumber "

                Dim dsRecv As DataSet = cls00Connection.getDataSet(strSqlRecv)

                Dim strSqlJrnv As String = "SELECT RefType FROM m02JrnvDet WHERE VoucherNumber " _
                        & " IN (SELECT VoucherNumber FROM m02JrnvDet WHERE RefType = '" & GetDsValue(dsSales, "VoucherNumber", i) & "' AND " _
                        & " VoucherNumber IN (SELECT VoucherNumber FROM m02Jrnv WHERE PostStatus = 'P' AND JournalDate < convert(date,'" & pCalPeriod & "',103))) " _
                        & " AND RefType <> '" & GetDsValue(dsSales, "VoucherNumber", i) & "' "
                Dim dsJrnv As DataSet = cls00Connection.getDataSet(strSqlJrnv)

                Dim lsARDC As New List(Of DataSet)
                Dim lsARCN As New List(Of DataSet)

                Dim tmpBalance As Decimal = Format2Value(GetDsValue(dsSales, "DebitBaseO", i))

                If RowCount(dsRecv) > 0 Then
                    For j = 0 To RowCount(dsRecv) - 1
                        Dim strSqlARDC As String = "SELECT DISTINCT A.SalesDate AS VoucherDate, A.DocType AS Type, A.VoucherNumber, 0.00 AS DebitO, SUM(A.AppliedBase) AS Amount, -SUM(B.ValueOriginal + B.GstOriginal) AS CreditO, 0.00 AS BalanceO, 0.00 as DebitBaseO, -SUM(B.ValueBase + B.GstBase) AS CreditBaseO, 0.00 AS BalanceBaseO," _
                            & "A.ContactType,A.CustCode,A.CalendarPeriod AS CalPeriod,'' AS Comments,A.ReferenceYour,A.Currency,B.MainRefCode AS RefDoc, '" & cls00Regional.String_Filter(vpStaffId) & "' AS EntryStaff " _
                            & " FROM m02Sales A, m02SalesDet B WHERE 1 = 1 AND A.VoucherNumber = B.VoucherNumber AND A.Source = 'REDC' AND A.PostStatus = 'P' AND DocType = 'ARDC' " _
                            & " AND A.SalesDate < convert(date,'" & pCalPeriod & "',103) AND A.SourceRef = '" & GetDsValue(dsRecv, "VoucherNumber", j) & "' AND A.SourceSQLID = '" & GetDsValue(dsRecv, "Code", j) & "' AND MainRefCode = '" & GetDsValue(dsSales, "VoucherNumber", i) & "' " _
                            & "GROUP BY A.SalesDate, A.DocType, A.VoucherNumber, A.ContactType,A.CustCode,A.CalendarPeriod,A.ReferenceYour,A.Currency,B.MainRefCode " _
                            & "ORDER BY A.SalesDate, A.CalendarPeriod, A.VoucherNumber"

                        Dim dsARDC As DataSet = cls00Connection.getDataSet(strSqlARDC)
                        lsARDC.Add(dsARDC)

                        tmpBalance = tmpBalance - Format2Value(GetDsValue(dsRecv, "CreditBaseO", j))

                        For k = 0 To RowCount(dsARDC) - 1
                            tmpBalance = tmpBalance - Format2Value(GetDsValue(dsARDC, "CreditBaseO", k))
                        Next

                    Next
                Else
                    For j = 0 To RowCount(dsJrnv) - 1
                        Dim strSqlARDC As String = "SELECT DISTINCT A.SalesDate AS VoucherDate, A.DocType AS Type, A.VoucherNumber, 0.00 AS DebitO, SUM(A.AppliedBase) AS Amount, -SUM(B.ValueOriginal + B.GstOriginal) AS CreditO, 0.00 AS BalanceO, 0.00 as DebitBaseO, -SUM(B.ValueBase + B.GstBase) AS CreditBaseO, 0.00 AS BalanceBaseO," _
                            & "A.ContactType,A.CustCode,A.CalendarPeriod AS CalPeriod,'' AS Comments,A.ReferenceYour,A.Currency,B.MainRefCode AS RefDoc, '" & cls00Regional.String_Filter(vpStaffId) & "' AS EntryStaff " _
                            & " FROM m02Sales A, m02SalesDet B WHERE 1 = 1 AND A.VoucherNumber = B.VoucherNumber AND A.Source = 'REDC' AND A.PostStatus = 'P' AND DocType = 'ARDC' " _
                            & " AND A.SalesDate < convert(date,'" & pCalPeriod & "',103) AND A.VoucherNumber = '" & GetDsValue(dsJrnv, "RefType", j) & "' " _
                            & "GROUP BY A.SalesDate, A.DocType, A.VoucherNumber, A.ContactType,A.CustCode,A.CalendarPeriod,A.ReferenceYour,A.Currency,B.MainRefCode " _
                            & "ORDER BY A.SalesDate, A.CalendarPeriod, A.VoucherNumber"

                        Dim dsARDC As DataSet = cls00Connection.getDataSet(strSqlARDC)
                        lsARDC.Add(dsARDC)

                        For k = 0 To RowCount(dsARDC) - 1
                            tmpBalance = tmpBalance - Format2Value(GetDsValue(dsARDC, "CreditBaseO", k))
                        Next

                    Next
                End If

                If tmpBalance <> 0 Then
                    Dim arrColumn() As String = {"VoucherDate", "Type", "VoucherNumber", "DebitO", "CreditO", "BalanceO", "DebitBaseO", "CreditBaseO", "BalanceBaseO", "ContactType", "CustCode", "CalPeriod", "Comments", "ReferenceYour", "Currency", "RefDoc", "EntryStaff", "Amount"}

                    Dim strColumn As String = String.Join(",", arrColumn)

                    Dim strSqlUpdate As String = "INSERT INTO m02AR29(" & strColumn & ") "

                    Dim strSalesValue As String = ""

                    If GetDsValue(dsSales, "Type", i).Equals("ARCN") Then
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

                    m02AR37_InsertData_RECV(GetDsValue(dsSales, "Type", i), dsRecv, lsARDC, lsARCN, dsJrnv)

                    dsRecv.Dispose()
                    dsJrnv.Dispose()
                    lsARDC.Clear()
                    lsARCN.Clear()

                    strSqlRecv = "SELECT DISTINCT A.ReceiptDate AS VoucherDate, 'RECV' AS Type, B.VoucherNumber, 0.00 AS DebitO, SUM(A.AppliedBase) AS Amount, SUM(B.ValueOriginal + B.GstOriginal) AS CreditO, 0.00 AS BalanceO, 0.00 AS DebitBaseO, SUM(B.ValueBase + B.GstBase) AS CreditBaseO, 0.00 AS BalanceBaseO, " _
                        & " A.ContactTypeAcc AS ContactType, A.CustomerCodeAcc AS CustCode, A.CalendarPeriod AS CalPeriod, '' AS Comments, A.Cheque AS ReferenceYour, '" & vppCurrBase & "' AS Currency, B.RefType AS RefDoc, '" & cls00Regional.String_Filter(vpStaffId) & "' AS EntryStaff, A.Code " _
                        & " FROM m02Recv A, m02RecvDet B WHERE 1 = 1 AND A.VoucherNumber = B.VoucherNumber AND A.PostStatus='P' AND SubCode IN('ARIN', 'ARLD') AND A.ContactTypeAcc Like '" & cls00Regional.String_Filter(pContactType) & "%' " _
                        & " AND A.CustomerCodeAcc LIKE '" & cls00Regional.String_Filter(pCustCode) & "%' " _
                        & " AND A.ReceiptDate = convert(date,'" & pCalPeriod & "',103) " & " AND RefType = '" & GetDsValue(dsSales, "VoucherNumber", i) & "' " _
                        & " GROUP BY B.RefType,A.ReceiptDate,B.VoucherNumber,A.ContactTypeAcc,A.CustomerCodeAcc,A.CalendarPeriod,A.Cheque, A.Code ORDER BY A.ReceiptDate, A.CalendarPeriod, B.VoucherNumber "

                    dsRecv = cls00Connection.getDataSet(strSqlRecv)

                    If RowCount(dsRecv) > 0 Then
                        For j = 0 To RowCount(dsRecv) - 1
                            Dim strSqlARDC As String = "SELECT DISTINCT A.SalesDate AS VoucherDate, A.DocType AS Type, A.VoucherNumber, 0.00 AS DebitO, SUM(A.AppliedBase) AS Amount, -SUM(B.ValueOriginal + B.GstOriginal) AS CreditO, 0.00 AS BalanceO, 0.00 as DebitBaseO, -SUM(B.ValueBase + B.GstBase) AS CreditBaseO, 0.00 AS BalanceBaseO," _
                           & "A.ContactType,A.CustCode,A.CalendarPeriod AS CalPeriod,'' AS Comments,A.ReferenceYour,A.Currency,B.MainRefCode AS RefDoc, '" & cls00Regional.String_Filter(vpStaffId) & "' AS EntryStaff " _
                           & " FROM m02Sales A, m02SalesDet B WHERE 1 = 1 AND A.VoucherNumber = B.VoucherNumber AND A.Source = 'REDC' AND A.PostStatus = 'P' AND DocType = 'ARDC' " _
                           & " AND A.SalesDate <= convert(date,'" & pCalPeriod & "',103) AND A.SourceRef = '" & GetDsValue(dsRecv, "VoucherNumber", j) & "' AND A.SourceSQLID = '" & GetDsValue(dsRecv, "Code", j) & "' AND MainRefCode = '" & GetDsValue(dsSales, "VoucherNumber", i) & "' " _
                           & "GROUP BY A.SalesDate, A.DocType, A.VoucherNumber, A.ContactType,A.CustCode,A.CalendarPeriod,A.ReferenceYour,A.Currency,B.MainRefCode " _
                           & "ORDER BY A.SalesDate, A.CalendarPeriod, A.VoucherNumber"

                            Dim dsARDC As DataSet = cls00Connection.getDataSet(strSqlARDC)
                            lsARDC.Add(dsARDC)

                        Next
                    Else
                        strSqlJrnv = "SELECT RefType FROM m02JrnvDet WHERE VoucherNumber " _
                            & " IN (SELECT VoucherNumber FROM m02JrnvDet WHERE RefType = '" & GetDsValue(dsSales, "VoucherNumber", i) & "' AND " _
                            & " VoucherNumber IN (SELECT VoucherNumber FROM m02Jrnv WHERE PostStatus = 'P' AND JournalDate = convert(date,'" & pCalPeriod & "',103))) " _
                            & " AND RefType <> '" & GetDsValue(dsSales, "VoucherNumber", i) & "' "
                        dsJrnv = cls00Connection.getDataSet(strSqlJrnv)

                        For j = 0 To RowCount(dsJrnv) - 1
                            Dim strSqlARDC As String = "SELECT DISTINCT A.SalesDate AS VoucherDate, A.DocType AS Type, A.VoucherNumber, 0.00 AS DebitO, SUM(A.AppliedBase) AS Amount, -SUM(B.ValueOriginal + B.GstOriginal) AS CreditO, 0.00 AS BalanceO, 0.00 as DebitBaseO, -SUM(B.ValueBase + B.GstBase) AS CreditBaseO, 0.00 AS BalanceBaseO," _
                                & "A.ContactType,A.CustCode,A.CalendarPeriod AS CalPeriod,'' AS Comments,A.ReferenceYour,A.Currency,B.MainRefCode AS RefDoc, '" & cls00Regional.String_Filter(vpStaffId) & "' AS EntryStaff " _
                                & " FROM m02Sales A, m02SalesDet B WHERE 1 = 1 AND A.VoucherNumber = B.VoucherNumber AND A.Source = 'REDC' AND A.PostStatus = 'P' AND DocType = 'ARDC' " _
                                & " AND A.SalesDate <= convert(date,'" & pCalPeriod & "',103) AND A.VoucherNumber = '" & GetDsValue(dsJrnv, "RefType", j) & "' " _
                                & "GROUP BY A.SalesDate, A.DocType, A.VoucherNumber, A.ContactType,A.CustCode,A.CalendarPeriod,A.ReferenceYour,A.Currency,B.MainRefCode " _
                                & "ORDER BY A.SalesDate, A.CalendarPeriod, A.VoucherNumber"

                            Dim dsARDC As DataSet = cls00Connection.getDataSet(strSqlARDC)
                            lsARDC.Add(dsARDC)

                        Next

                    End If

                    m02AR37_InsertData_RECV(GetDsValue(dsSales, "Type", i), dsRecv, lsARDC, lsARCN, dsJrnv)
                End If
            Next

            m02AR37_InsertData_AsPerToday = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Private Function m02AR37_InsertData_RECV(ByVal pSalesDocType As String, ByVal pDSRecv As DataSet, ByVal pLSARDC As List(Of DataSet), ByVal pLSARCN As List(Of DataSet), ByVal pDSJrnv As DataSet) As Boolean
        m02AR37_InsertData_RECV = False
        Try
            If RowCount(pDSRecv) > 0 Then
                For i = 0 To RowCount(pDSRecv) - 1
                    m02AR37_InsertData_Det(pDSRecv, i)

                    For j = 0 To RowCount(pLSARDC(i)) - 1
                        m02AR37_InsertData_Det(pLSARDC(i), j)
                    Next

                Next
            Else
                For i = 0 To RowCount(pDSJrnv) - 1
                    For j = 0 To RowCount(pLSARDC(i)) - 1
                        m02AR37_InsertData_Det(pLSARDC(i), j)
                    Next

                Next
            End If

            m02AR37_InsertData_RECV = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Private Function m02AR37_InsertData_Det(ByVal pDS As DataSet, ByVal pIndex As Integer) As Boolean
        m02AR37_InsertData_Det = False
        Try
            Dim arrColumn() As String = {"VoucherDate", "Type", "VoucherNumber", "DebitO", "CreditO", "BalanceO", "DebitBaseO", "CreditBaseO", "BalanceBaseO", "ContactType", "CustCode", "CalPeriod", "Comments", "ReferenceYour", "Currency", "RefDoc", "EntryStaff", "Amount"}

            Dim strColumn As String = String.Join(",", arrColumn)

            Dim strSqlUpdate As String = "INSERT INTO m02AR29(" & strColumn & ") "

            If GetDsValue(pDS, "Type", pIndex).Equals("RECV") Then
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
                        If column = "ReferenceYour" Then
                            strValue = strValue & "'" & cls00Regional.String_Filter(Strings.Left(GetDsValue(pDS, column, pIndex), 25)) & "',"
                        Else
                            strValue = strValue & "'" & cls00Regional.String_Filter(GetDsValue(pDS, column, pIndex)) & "',"
                        End If
                End Select
            Next
            strValue = strValue.Substring(0, strValue.Length - 1)

            Dim strSqUpdatel As String = strSqlUpdate & " VALUES (" & strValue & ")"

            cls00Connection.UpdateData(strSqUpdatel)

            m02AR37_InsertData_Det = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Private Sub m02AR34_GetAging_year(ByVal pContactType As String, ByVal pCustCode As String, ByVal pCalPeriod As String)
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

        Dim LastDayOfMonth As Date = ConvertDate.Date.AddDays(-(ConvertDate.Day - 1)).AddMonths(1).AddDays(-1)
        Dim DateString As String = Format(LastDayOfMonth, "yyyy-MM-dd")
        Dim dsTemp As DataSet = Nothing, strSql As String
        strSql = " WHERE ValueBase+GstBase-PeriodPaid-PeriodCredit <> 0 and " &
                " ContactType = '" & cls00Regional.String_Filter(pContactType) & "' AND " &
                " CustCode = '" & cls00Regional.String_Filter(pCustCode) & "' and PostStatus ='P' " &
                " group by CustCode , datediff(month,'" & DateString & "', SalesDate) "

        Dim strSql2 As String = " WHERE " &
        " ContactType = '" & cls00Regional.String_Filter(pContactType) & "' AND " &
        " CustCode = '" & cls00Regional.String_Filter(pCustCode) & "' " &
        "  "

        ' Credit 
        dsTemp = cls00Connection.getDataSet("Select CustCode , datediff(month,'" & DateString & "', SalesDate) As CalMonth  , SUM(ValueBase+GstBase-PeriodPaid-PeriodCredit) as Bal from m02Sales " & strSql, vpConnStr)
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

        cls00Connection.UpdateData("UPDATE m02AR29 SET  " &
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

    Private Sub m02AR34_GetAging_year_AsPerToday(ByVal pContactType As String, ByVal pCustCode As String, ByVal pCalPeriod As String)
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

        'Dim yr As String = Left(pCalPeriod, 4)
        'Dim Mt = Mid(pCalPeriod, 5, 2)
        'Dim ConvertDate As Date = Format(DateSerial(yr, Mt, "01"), "yyyy-MM-dd")
        Dim LastDayOfMonth As Date = pCalPeriod

        Dim DateString As String = Format(LastDayOfMonth, "yyyy-MM-dd")
        Dim dsTemp As DataSet = Nothing, strSql As String
        strSql = " WHERE ValueBase+GstBase-PeriodPaid-PeriodCredit <> 0 and " &
                " ContactType = '" & cls00Regional.String_Filter(pContactType) & "' AND " &
                " CustCode = '" & cls00Regional.String_Filter(pCustCode) & "' and PostStatus ='P' " &
                " group by CustCode , datediff(month,'" & DateString & "', SalesDate) "

        Dim strSql2 As String = " WHERE " &
        " ContactType = '" & cls00Regional.String_Filter(pContactType) & "' AND " &
        " CustCode = '" & cls00Regional.String_Filter(pCustCode) & "' " &
        "  "

        ' Credit 
        dsTemp = cls00Connection.getDataSet("Select CustCode , datediff(month,'" & DateString & "', SalesDate) As CalMonth  , SUM(ValueBase+GstBase-PeriodPaid-PeriodCredit) as Bal from m02Sales " & strSql, vpConnStr)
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

        cls00Connection.UpdateData("UPDATE m02AR29 SET  " &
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

    Private Sub m02AR34_BringFoward_year(ByVal pContactType As String, ByVal pCustCode As String, ByVal pCalPeriod As String)
        Dim dsTemp As DataSet = Nothing
        Dim strSql As String, strPeriodB4 As String
        Dim dblDebitO As Double, dblCreditO As Double, dblDebitBaseO As Double, dblCreditBaseO As Double

        strPeriodB4 = Left(pCalPeriod, 4) & Format(Val(Right(pCalPeriod, 2)) - 1, "00")
        strSql = " WHERE " &
                "ContactType = '" & cls00Regional.String_Filter(pContactType) & "' AND " &
                "CustCode = '" & cls00Regional.String_Filter(pCustCode) & "' AND " &
                "CalPeriod <= '" & cls00Regional.String_Filter(strPeriodB4) & "' "

        ' Get the B/F value
        dsTemp = cls00Connection.getDataSet("SELECT SUM(DEBITO-CREDITO) AS A,SUM(DEBITBaseO-CREDITBaseO) AS B " _
                                           & "FROM m02AR29 " & strSql, vpConnStr)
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
            cls00Connection.UpdateData("INSERT INTO m02AR29(VoucherDate,Type,VoucherNumber,DebitO,CreditO,BalanceO,DebitBaseO,CreditBaseO,BalanceBaseO," &
                "ContactType,CustCode,CalPeriod,Comments,ReferenceYour,Currency," &
                "Debit30,Debit60,Debit90,Debit120,Debit121,Debit150,Debit180,Debit210,Debit240,Debit270,Debit300,Debit330,Debit360," &
                "DebitBase30,DebitBase60,DebitBase90,DebitBase120,DebitBase121,DebitBase150,DebitBase180,DebitBase210,DebitBase240,DebitBase270,DebitBase300,DebitBase330,DebitBase360, DebitBase360Greater) " &
                "SELECT TOP 1 NULL,'','B / F'," & dblDebitO & "," & dblCreditO & "," & (dblDebitO - dblCreditO) & "," & dblDebitBaseO & "," & dblCreditBaseO & "," & (dblDebitBaseO - dblCreditBaseO) & "," &
                "'" & cls00Regional.String_Filter(pContactType) & "','" & cls00Regional.String_Filter(pCustCode) & "','','','',Currency," &
                "Debit30,Debit60,Debit90,Debit120,Debit121,Debit150,Debit180,Debit210,Debit240,Debit270,Debit300,Debit330,Debit360," &
                "DebitBase30,DebitBase60,DebitBase90,DebitBase120,DebitBase121,DebitBase150,DebitBase180,DebitBase210,DebitBase240,DebitBase270,DebitBase300,DebitBase330,DebitBase360 ,DebitBase360Greater " &
                "FROM m02AR29 " & strSql, vpConnStr)
        End If

        ' Delete the past records
        cls00Connection.UpdateData("DELETE FROM m02AR29 " & strSql & " AND VoucherDate IS NOT NULL ", vpConnStr)
    End Sub

    Public Function m02Sales_isVoucherSerialNoUsed(ByVal pSerialNo As String) As Boolean
        m02Sales_isVoucherSerialNoUsed = False
        Dim dsExists As DataSet = cls00Connection.getDataSet("Select * from m02SalesDet where CostCode='" & cls00Regional.String_Filter(pSerialNo) & "' And SubCode='PVOU' And VoucherNumber In (select VoucherNumber from m02Sales where (PostStatus='O' Or PostStatus='P'))")
        If RowCount(dsExists) > 0 Then
            m02Sales_isVoucherSerialNoUsed = True
            vpRefType = GetDsValue(dsExists, "VoucherNumber")
        End If

        dsExists.Clear()
        dsExists.Dispose()
    End Function

    Public Function m02Sales_isGeneratedReceipt(ByVal pVoucherNumber As String) As Boolean
        m02Sales_isGeneratedReceipt = False
        Dim dsReceipt As New DataSet
        dsReceipt = cls00Connection.getDataSet("select VoucherNumber from m02RecvDet where RefType='" & cls00Regional.String_Filter(pVoucherNumber) & "'")
        If RowCount(dsReceipt) > 0 Then
            m02Sales_isGeneratedReceipt = True
        End If

        dsReceipt.Clear()
        dsReceipt.Dispose()
    End Function

    Private Sub m02Sales_UpdateVoucher(ByVal pAction As String, ByVal pCode As String)
        Try
            Dim ds02SalesDet As DataSet = cls00Connection.getDataSet("select A.*, B.SalesDate,B.Branch from m02SalesDet A Inner Join m02Sales B On A.VoucherNumber=B.VoucherNumber where A.Code=" & pCode)
            If RowCount(ds02SalesDet) <= 0 Then Exit Sub

            Select Case pAction
                Case "U"
                    Dim StrDate As String = ""
                    If IsDate(GetDsValue(ds02SalesDet, "SalesDate")) Then
                        StrDate = CDate(GetDsValue(ds02SalesDet, "SalesDate")).ToString("dd/MM/yyyy")
                    Else
                        StrDate = Now.ToString("dd/MM/yyyy")
                    End If
                    Dim dsLength As New DataSet
                    dsLength = pGetTableFields("m18VoucherTrans", vpConnStr)

                    Dim sqlStr As String = "Insert Into m18VoucherTrans(VoucherNumber ,TranType, TranDate ,Debit, Credit , EntryStaff, EntryDate, LastAddEditStaff, LastAddEditDate, TranTo, RefDocNo, ModuleX,WebCreateDeviceID,WebCreateSource,WebFlowFrom,WebFlowTo,WebEditSource,WebLastEditDevice,BranchUsed)"
                    sqlStr = sqlStr & "VALUES(N'" & cls00Regional.String_Filter(Strings.Left(GetDsValue(ds02SalesDet, "RefType"), pGetFieldLength(dsLength, "VoucherNumber"))) & "', " &
                                        "'USED',Convert(datetime,'" & CDate(StrDate) & "',103),0," & Val(GetDsValue(ds02SalesDet, "ValueBase")) * -1 & ", " &
                                        "N'" & cls00Regional.String_Filter(Strings.Left(vpStaffId, pGetFieldLength(dsLength, "EntryStaff"))) & "', getDate(), " &
                                        "N'" & cls00Regional.String_Filter(Strings.Left(vpStaffId, pGetFieldLength(dsLength, "LastAddEditStaff"))) & "', getDate(), " &
                                        "N'" & cls00Regional.String_Filter(Strings.Left(GetDsValue(ds02SalesDet, "ItemCode"), pGetFieldLength(dsLength, "TranTo"))) & "', " &
                                        "N'" & cls00Regional.String_Filter(Strings.Left(GetDsValue(ds02SalesDet, "VoucherNumber"), pGetFieldLength(dsLength, "RefDocNo"))) & "','ARIN'" &
                                        ",N'" & cls00Regional.String_Filter(Strings.Left(Strings.Left(SystemInformation.ComputerName, 25), pGetFieldLength(dsLength, "WebCreateDeviceID"))) & "','ZS','ZS','ZS','ZS'" &
                                        ",N'" & cls00Regional.String_Filter(Strings.Left(Strings.Left(SystemInformation.ComputerName, 25), pGetFieldLength(dsLength, "WebLastEditDevice"))) & "'" &
                                        ",N'" & cls00Regional.String_Filter(Strings.Left(Strings.Left(GetDsValue(ds02SalesDet, "Branch"), 100), pGetFieldLength(dsLength, "BranchUsed"))) & "'" &
                                        ")"
                    cls00Connection.UpdateData(sqlStr)

                    dsLength.Clear()
                    dsLength = pGetTableFields("m18Voucher", vpConnStr)
                    sqlStr = "update m18Voucher set St='U', BranchUsed='" & GetDsValue(ds02SalesDet, "Branch") & "',UsedBy=N'" & cls00Regional.String_Filter(Strings.Left(GetDsValue(ds02SalesDet, "ItemCode"), pGetFieldLength(dsLength, "IssueTo"))) & "', UsedDate=Convert(datetime,'" & CDate(StrDate) & "',103), WebFlowFrom='ZS',WebFlowTo='ZS',WebEditSource='ZS',WebLastEditDevice=N'" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, pGetFieldLength(dsLength, "WebLastEditDevice"))) & "' where VoucherNumber='" & cls00Regional.String_Filter(GetDsValue(ds02SalesDet, "RefType")) & "'"
                    cls00Connection.UpdateData(sqlStr)

                    dsLength.Clear()
                    dsLength.Dispose()
                Case "R"
                    If vpMod1303 Then
                        Dim dsTrans As New DataSet
                        dsTrans = cls00Connection.getDataSet("select code from m18VoucherTrans where VoucherNumber=N'" & cls00Regional.String_Filter(GetDsValue(ds02SalesDet, "RefType")) & "' And ModuleX='ARIN' And RefDocNo=N'" & cls00Regional.String_Filter(GetDsValue(ds02SalesDet, "VoucherNumber")) & "'")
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
                    Dim VoucherNo = cls00Regional.String_Filter(GetDsValue(ds02SalesDet, "RefType"))
                    Dim lastSt = "O"
                    cls00Connection.UpdateData("delete from m18VoucherTrans where VoucherNumber=N'" & VoucherNo & "' And ModuleX='ARIN' And RefDocNo=N'" & cls00Regional.String_Filter(GetDsValue(ds02SalesDet, "VoucherNumber")) & "'")
                    Using ds = cls00Connection.getDataSet("Select top 1 TranType from m18VoucherTrans where VoucherNumber=N'" & VoucherNo & "' Order By TranDate Desc")
                        If RowCount(ds) > 0 Then
                            lastSt = GetDsValue(ds, "TranType").Substring(0, 1)
                        End If
                    End Using
                    cls00Connection.UpdateData("update m18Voucher set St='" & lastSt & "', BranchUsed='', UsedBy='', UsedDate=Null,  WebFlowFrom='ZS',WebFlowTo='ZS',WebEditSource='ZS',WebLastEditDevice=N'" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "' where VoucherNumber='" & cls00Regional.String_Filter(GetDsValue(ds02SalesDet, "RefType")) & "'")
            End Select

            ds02SalesDet.Clear()
            ds02SalesDet.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub pAddSalesDetWHLoca(ByVal pDs02SalesDet As DataSet, ByVal Index As Integer)
        Dim dsLocation, dsOnHand, dsStkLocaOnHand As New DataSet
        Try
            cls00Connection.UpdateData("DELETE FROM m02SalesDetWhLoca WHERE RefSQLID=" & GetDsValue(pDs02SalesDet, "code", Index))
            dsLocation = cls00Connection.getDataSet("select location from m14Location order by seq")
            If RowCount(dsLocation) <= 0 Then Exit Sub
            Dim qty As Decimal = Val(GetDsValue(pDs02SalesDet, "Quantity", Index))
            Dim voucherNo, sqlWHLoca, stockID, staffID, strLocation, strStkLoca, unitMS As String
            Dim qtyWHLoca, UnitOriginal, UnitBase, ValueOriginal, ValueBase, CostValue, AvgCost As Decimal
            Dim intSqlCode As Integer
            Dim FromSalesOrCreditNote As Decimal = False
            staffID = cls00Regional.String_Filter(vpStaffId)
            voucherNo = cls00Regional.String_Filter(GetDsValue(pDs02SalesDet, "VoucherNumber", Index))
            stockID = cls00Regional.String_Filter(GetDsValue(pDs02SalesDet, "RefType", Index))
            dsOnHand = cls00Connection.getDataSet(" SELECT 1 FROM m14StockOnhand WHERE STOCKID='" & stockID & "'")
            If RowCount(dsOnHand) <= 0 Then Exit Sub
            For j = 0 To RowCount(dsLocation) - 1
                Dim location As String = cls00Regional.String_Filter(GetDsValue(dsLocation, "location", j))
                dsStkLocaOnHand = cls00Connection.getDataSet("select A.ONHAND,A.Location,A.StkLoca,A.code from m14StockOnHand A Left Outer Join 
                                                                m14StkLoca B on A.Location=B.Location and A.STKLOCA=b.StkLoca where A.STOCKID='" & stockID & "' 
                                                                AND B.Location='" & location & "'  order by Sequence")
                If RowCount(dsStkLocaOnHand) > 0 Then
                    For k = 0 To RowCount(dsStkLocaOnHand) - 1
                        If Val(dsStkLocaOnHand.Tables(0).Rows(k)!OnHand & "") > 0 OrElse (Val(dsStkLocaOnHand.Tables(0).Rows(k)!OnHand & "") = 0 AndAlso qty < 0) Then
                            FromSalesOrCreditNote = True
                        End If

                        If FromSalesOrCreditNote Then
                            If Val(dsStkLocaOnHand.Tables(0).Rows(k)!OnHand & "") >= qty Then
                                qtyWHLoca = qty
                                intSqlCode = cls02Sales.InitSqlCode("m02SalesDetWhLoca", "VoucherNumber", "StockID", vpStaffId, vpConnStr)
                                strLocation = location
                                strStkLoca = GetDsValue(dsStkLocaOnHand, "StkLoca", k)
                                unitMS = GetDsValue(pDs02SalesDet, "UnitMs", Index)
                                strLocation = cls00Regional.String_Filter(strLocation)
                                strStkLoca = cls00Regional.String_Filter(strStkLoca)
                                unitMS = cls00Regional.String_Filter(unitMS)
                                UnitOriginal = Format2Value(GetDsValue(pDs02SalesDet, "UnitOriginal", Index))
                                UnitBase = Format2Value(GetDsValue(pDs02SalesDet, "UnitBase", Index))
                                ValueOriginal = Format2Value(GetDsValue(pDs02SalesDet, "ValueOriginal", Index))
                                ValueBase = Format2Value(GetDsValue(pDs02SalesDet, "ValueBase", Index))
                                If vpUpdateSalesFromModule_CHH = "CHH" Then
                                    CostValue = Format2Value(cls14Stock.m14Stock_AvgCost(GetDsValue(pDs02SalesDet, "RefType", Index))) * Format2Value(qtyWHLoca)
                                Else
                                    CostValue = Format2Value(GetDsValue(pDs02SalesDet, "COSTVALUE", Index))
                                End If
                                AvgCost = Format2Value(GetDsValue(pDs02SalesDet, "AVGCOST", Index))
                                sqlWHLoca = "update  m02SalesDetWhLoca set VoucherNumber='" & voucherNo & "',StockID='" & stockID & "',Location='" & strLocation & "',StkLoca='" & strStkLoca & "',RefSQLID=" & GetDsValue(pDs02SalesDet, "code", Index) & ",QtyWHLoca=" & qtyWHLoca & ",UnitMS='" & unitMS & "',UnitOriginal=" & UnitOriginal & ",UnitBase=" & UnitBase & ",ValueOriginal=" & ValueOriginal & ",ValueBase=" & ValueBase & ",CostValue=" & CostValue & ",AvgCost=" & AvgCost & "  where code=" & intSqlCode
                                cls00Connection.UpdateData(sqlWHLoca)
                                Exit Sub
                            Else
                                qty = qty - Val(dsStkLocaOnHand.Tables(0).Rows(k)!OnHand & "")
                                qtyWHLoca = Val(dsStkLocaOnHand.Tables(0).Rows(k)!OnHand & "")
                                intSqlCode = cls02Sales.InitSqlCode("m02SalesDetWhLoca", "VoucherNumber", "StockID", vpStaffId, vpConnStr)
                                strLocation = GetDsValue(dsLocation, "Location", j)
                                strStkLoca = GetDsValue(dsStkLocaOnHand, "StkLoca", k)
                                unitMS = GetDsValue(pDs02SalesDet, "UnitMs", Index)
                                strLocation = cls00Regional.String_Filter(strLocation)
                                strStkLoca = cls00Regional.String_Filter(strStkLoca)
                                unitMS = cls00Regional.String_Filter(unitMS)
                                UnitOriginal = Format2Value(GetDsValue(pDs02SalesDet, "UnitOriginal", Index))
                                UnitBase = Format2Value(GetDsValue(pDs02SalesDet, "UnitBase", Index))
                                ValueOriginal = Format2Value(GetDsValue(pDs02SalesDet, "ValueOriginal", Index))
                                ValueBase = Format2Value(GetDsValue(pDs02SalesDet, "ValueBase", Index))
                                If vpUpdateSalesFromModule_CHH = "CHH" Then
                                    CostValue = Format2Value(cls14Stock.m14Stock_AvgCost(GetDsValue(pDs02SalesDet, "RefType", Index))) * Format2Value(qtyWHLoca)
                                Else
                                    CostValue = Format2Value(GetDsValue(pDs02SalesDet, "COSTVALUE", Index))
                                End If
                                AvgCost = Format2Value(GetDsValue(pDs02SalesDet, "AVGCOST", Index))
                                sqlWHLoca = "update  m02SalesDetWhLoca set VoucherNumber='" & voucherNo & "',StockID='" & stockID & "',Location='" & strLocation & "',StkLoca='" & strStkLoca & "',RefSQLID=" & GetDsValue(pDs02SalesDet, "code", Index) & ",QtyWHLoca=" & qtyWHLoca & ",UnitMS='" & unitMS & "',UnitOriginal=" & UnitOriginal & ",UnitBase=" & UnitBase & ",ValueOriginal=" & ValueOriginal & ",ValueBase=" & ValueBase & ",CostValue=" & CostValue & ",AvgCost=" & AvgCost & "  where code=" & intSqlCode
                                cls00Connection.UpdateData(sqlWHLoca)
                            End If
                        End If
                    Next
                End If
            Next
        Catch ex As Exception
            Throw ex
        Finally
            dsLocation.Dispose()
            dsOnHand.Dispose()
            dsStkLocaOnHand.Dispose()
        End Try
    End Sub

    Public Sub pDeleteSalesDetWHLoca(ByVal pCode As Integer)

        Try
            cls00Connection.UpdateData("delete from m02SalesDetWhLoca where RefSQLID=" & pCode)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub pGetLedgerCode(ByVal pContactType As String, ByVal pCustCode As String, ByVal pSubCode As String, ByVal pStockID As String, ByRef pLedgerCode As String,
                               ByRef pSubLedgerCode As String)

        If pContactType = "COMPANY" Then
            Dim dsTmp As DataSet = cls00Connection.getDataSet(" select * from m03CompanyDefaultLedger where (module = 'SALESINV' OR module = 'ARIN') and SubCode = '" _
               & cls00Regional.String_Filter(pSubCode) & "' and  CompanyID = '" & cls00Regional.String_Filter(pCustCode) & "'")
            If RowCount(dsTmp) > 0 Then
                pLedgerCode = GetDsValue(dsTmp, "Ledger")
                pSubLedgerCode = GetDsValue(dsTmp, "SubLedger")
                Exit Sub
            End If

            dsTmp.Clear()
            dsTmp.Dispose()
        End If

        If cls14Stock.m14Stock_SsLdgr(pStockID) <> "" Then
            pLedgerCode = cls14Stock.m14Stock_SsLdgr(pStockID)
            pSubLedgerCode = cls14Stock.m14Stock_Sssuld(pStockID)
            Exit Sub
        End If
    End Sub

    Public Sub AutoCloseCompleteSO(ByVal pVoucherNumber As String)
        Try
            cls00Connection.UpdateData("UPDATE m02So SET CloseStatus='C', CloseDate=GetDate() WHERE SoNumber In ( 
                                     SELECT DISTINCT SoNumber		
                                      From m02SalesDet
                                      WHERE VoucherNumber = '" & pVoucherNumber & "' 
                                      AND ISNULL(SoNumber, '') <> ''
                                      AND SoNumber NOT IN
                                      (
                                      SELECT DISTINCT A.SoNumber FROM 
                                      (SELECT
                                        SoNumber,RefType,
                                        SUM(QuantityOrder) AS TotalQuantityOrder
                                      FROM m02SoDet 
                                      WHERE SoNumber IN (SELECT
                                        SoNumber		
                                      FROM m02SalesDet
                                      WHERE VoucherNumber = '" & pVoucherNumber & "' 
                                      AND ISNULL(SoNumber, '') <> '')
                                      GROUP BY SoNumber,RefType
                                      ) A
                                      LEFT OUTER JOIN
                                      (
                                      SELECT B.SoNumber,RefType,SUM(B.Quantity) AS TotalSalesQuantity FROM m02Sales A LEFT OUTER JOIN m02SalesDet B
                                      ON A.VoucherNumber=B.VoucherNumber
                                      WHERE A.PostStatus='P' AND ISNULL(SoNumber, '') <> ''
                                      GROUP BY SoNumber,RefType
                                      ) B 
                                      ON A.SoNumber=B.SoNumber AND A.Reftype=B.RefType
                                      WHERE ISNULL(TotalQuantityOrder,0)<>ISNULL(TotalSalesQuantity,0)
                                      ) ) AND CloseStatus<>'C' ")

            'cls00Connection.UpdateData("UPDATE m02So SET CloseStatus='C', CloseDate=GetDate() WHERE SoNumber In ( " &
            '                        " SELECT A.SoNumber
            '                          FROM (SELECT
            '                            SoNumber,
            '                            SUM(QuantityOrder) AS TotalQuantityOrder
            '                          FROM m02SoDet 
            '                          WHERE SoNumber IN (SELECT
            '                            SoNumber		
            '                          FROM m02SalesDet
            '                          WHERE VoucherNumber = '" & pVoucherNumber & "' 
            '                          AND ISNULL(SoNumber, '') <> '')
            '                          GROUP BY SoNumber
            '                          ) A
            '                          LEFT OUTER JOIN
            '                          (
            '                          SELECT B.SoNumber,SUM(B.Quantity) AS TotalSalesQuantity FROM m02Sales A LEFT OUTER JOIN m02SalesDet B
            '                          ON A.VoucherNumber=B.VoucherNumber 
            '                          WHERE A.PostStatus='P'
            '                          GROUP BY SoNumber
            '                          ) B 
            '                          ON A.SoNumber=B.SoNumber
            '                          WHERE TotalQuantityOrder=TotalSalesQuantity) AND CloseStatus<>'C' ")

            'cls00Connection.UpdateData("UPDATE m02So SET CloseStatus='C', CloseDate=GetDate() WHERE SoNumber In ( " &
            '                    " SELECT T.SoNumber FROM " &
            '                    " (SELECT A.SoNumber, A.Code, SUM(A.QuantityOrder) As QuantityOrder, SUM(B.Quantity) As QuantityBill " &
            '                    " FROM m02SoDet A Left Outer Join m02SalesDet B On A.SoNumber=B.SoNumber And A.Code=B.SoCode " &
            '                    " WHERE A.SoNumber In (SELECT SoNumber FROM m02SalesDet WHERE VoucherNumber='" & pVoucherNumber & "' AND IsNull(SoNumber, '')<>'') " &
            '                    " And (B.VoucherNumber Is Null Or B.VoucherNumber In (SELECT VoucherNumber FROM m02Sales WHERE PostStatus='P')) " &
            '                    " Group By A.SoNumber, A.Code " &
            '                    " Having SUM(A.QuantityOrder)<=SUM(B.Quantity)) As T " &
            '                    " Inner Join m02SODet B On T.SoNumber=B.SoNumber " &
            '                    " Group By T.SoNumber " &
            '                    " Having Sum(B.Code)=Sum(T.Code) )")
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub ReOpenCompleteSO(ByVal pVoucherNumber As String)
        Try
            cls00Connection.UpdateData("UPDATE m02So SET CloseStatus='O', CloseDate=NULL WHERE SoNumber In (SELECT
                                        SoNumber
                                      FROM m02SoDet
                                      WHERE SoNumber IN (SELECT
                                        SoNumber
                                      FROM m02SalesDet
                                      WHERE VoucherNumber = '" & pVoucherNumber & "' 
                                      AND ISNULL(SoNumber, '') <> '')
                                      GROUP BY SoNumber) ")

            'cls00Connection.UpdateData("UPDATE m02So SET CloseStatus='O', CloseDate=NULL WHERE SoNumber In ( " &
            '                    " SELECT T.SoNumber FROM " &
            '                    " (SELECT A.SoNumber, A.Code, SUM(A.QuantityOrder) As QuantityOrder, SUM(B.Quantity) As QuantityBill " &
            '                    " FROM m02SoDet A Left Outer Join m02SalesDet B On A.SoNumber=B.SoNumber And A.Code=B.SoCode " &
            '                    " WHERE A.SoNumber In (SELECT SoNumber FROM m02SalesDet WHERE VoucherNumber='" & pVoucherNumber & "' AND IsNull(SoNumber, '')<>'') " &
            '                    " And (B.VoucherNumber Is Null Or B.VoucherNumber In (SELECT VoucherNumber FROM m02Sales WHERE VoucherNumber='" & pVoucherNumber & "' Or PostStatus='P')) " &
            '                    " Group By A.SoNumber, A.Code " &
            '                    " Having SUM(A.QuantityOrder)<=SUM(B.Quantity)) As T " &
            '                    " Inner Join m02SODet B On T.SoNumber=B.SoNumber " &
            '                    " Group By T.SoNumber " &
            '                    " Having Sum(B.Code)=Sum(T.Code) )")
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Private Sub m02Sales_UpdateHPIN(ByVal pAction As String, ByVal pHP_AC As String, ByVal pVoucherNumber As String)
        Try
            If pAction.ToUpper = "U" Then
                cls00Connection.UpdateDataZW("UPDATE HpMast01 SET GSTInvGen=1, GSTInvNo='" & cls00Regional.String_Filter(pVoucherNumber) & "' WHERE HP_AC='" & cls00Regional.String_Filter(pHP_AC) & "'")
            Else
                cls00Connection.UpdateDataZW("UPDATE HpMast01 SET GSTInvGen=0 WHERE HP_AC='" & cls00Regional.String_Filter(pHP_AC) & "'")
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Private Sub m02Sales_UpdateWOCLUnclaim(ByVal pWorkOrderID As String)
        Try
            Dim strsql As String = ""
            strsql = "Update m19ThirdPartyMaster set UnclaimAmt=(select sum(A.valuebase*-1) from m02salesdet A inner join m02sales B on A.VoucherNumber=B.VoucherNumber Where B.PostStatus='P' and A.SubCode='WOCL' AND A.ItemCode='Unclaimable' and A.Reftype='" & pWorkOrderID & "') Where WorkOrderID ='" & pWorkOrderID & "'"
            cls00Connection.UpdateData(strsql)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub GetOutstandingBalanceValue(ByVal pVoucherNumber As String, ByRef pBalOriginal As Decimal, ByRef pBalBased As Decimal, Optional ByVal pRecvDetCode As Decimal = 0, Optional ByVal pJrnvDetCode As Decimal = 0)
        Try
            pBalOriginal = 0
            pBalBased = 0

            Dim strExcludeRecv As String = ""
            Dim strExcludeJrnv As String = ""

            If pRecvDetCode <> 0 Then
                strExcludeRecv = " And A.Code<>" & pRecvDetCode
            End If

            If pJrnvDetCode <> 0 Then
                strExcludeJrnv = " And A.Code<>" & pJrnvDetCode
            End If

            Dim strSql As String = " SELECT AppliedBase-ReceiptBase-CreditBase" &
                        " - IsNull((SELECT SUM(A.AppliedBase) FROM m02RecvDet A Inner Join m02Recv B ON A.VoucherNumber=B.VoucherNumber WHERE A.SubCode='ARIN' AND A.RefType=m02Sales.VoucherNumber AND B.PostStatus='O' " & strExcludeRecv & "), 0) " &
                        " - IsNull((SELECT SUM(A.CreditBase) FROM m02JrnvDet A Inner Join m02Jrnv B ON A.VoucherNumber=B.VoucherNumber WHERE A.Sub='ARIN' AND A.RefType=m02Sales.VoucherNumber AND B.PostStatus='O' " & strExcludeJrnv & "), 0) As AppliedBalBased, " &
                        " AppliedOriginal-ReceiptOriginal-CreditOriginal " &
                        " - IsNull((SELECT SUM(A.AppliedOriginal) FROM m02RecvDet A Inner Join m02Recv B ON A.VoucherNumber=B.VoucherNumber WHERE A.SubCode='ARIN' AND A.RefType=m02Sales.VoucherNumber AND B.PostStatus='O' " & strExcludeRecv & "), 0) " &
                        " - IsNull((SELECT SUM(A.CreditOriginal) FROM m02JrnvDet A Inner Join m02Jrnv B ON A.VoucherNumber=B.VoucherNumber WHERE A.Sub='ARIN' AND A.RefType=m02Sales.VoucherNumber AND B.PostStatus='O' " & strExcludeJrnv & "), 0) As AppliedBalOriginal " &
                        " FROM m02Sales WHERE VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "'"

            Dim dsTmp As DataSet = cls00Connection.getDataSet(strSql)
            If RowCount(dsTmp) > 0 Then
                pBalOriginal = Val(GetDsValue(dsTmp, "AppliedBalOriginal"))
                pBalBased = Val(GetDsValue(dsTmp, "AppliedBalBased"))
            End If

            dsTmp.Clear()
            dsTmp.Dispose()

        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub RecelculateJobOrderBillAmount(ByVal pVoucherNumber As String)
        Try
            If Not vpMod2414 Then Exit Sub

            Dim lsRecalcJobOrderNo As IList(Of String) = New List(Of String)

            Dim ds02Sales As DataSet = cls00Connection.getDataSet("SELECT Project FROM m02Sales WHERE VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "'")
            If RowCount(ds02Sales) > 0 Then
                If GetDsValue(ds02Sales, "Project") <> "" Then
                    lsRecalcJobOrderNo.Add(GetDsValue(ds02Sales, "Project"))
                End If
            End If

            Dim ds02SalesDet As DataSet = cls00Connection.getDataSet("SELECT JobOrder FROM m02SalesDet WHERE VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "'")
            For i = 0 To RowCount(ds02SalesDet) - 1
                If GetDsValue(ds02SalesDet, "JobOrder", i) <> "" AndAlso Not lsRecalcJobOrderNo.Contains(GetDsValue(ds02SalesDet, "JobOrder", i)) Then
                    lsRecalcJobOrderNo.Add(GetDsValue(ds02SalesDet, "JobOrder", i))
                End If
            Next

            ds02SalesDet.Clear()
            ds02SalesDet.Dispose()

            ds02Sales.Clear()
            ds02Sales.Dispose()

            For Each JobOrderNo In lsRecalcJobOrderNo
                Call cls24Service.SetJobOrderBilledAmount(JobOrderNo)
            Next
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Function pUpdateTaxType(ByVal pVoucherNumber As String, ByVal pSubCode As String, ByVal pGST As String) As String
        pUpdateTaxType = pGST

        If pSubCode = "" Then Exit Function

        Try
            Select Case pSubCode
                Case "STCK", "STID"
                    Dim ds As New DataSet
                    ds = cls00Connection.getDataSet("Select * FROM m03CompanyDefaultLedger where CompanyID = " &
                                                    "(Select custcode from m02Sales where vouchernumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "')", vpConnStr)
                    If RowCount(ds) > 0 Then
                        pUpdateTaxType = cls00Regional.String_Filter(GetDsValue(ds, "GSTType"))
                    Else
                        Dim dsGst As New DataSet
                        dsGst = cls00Connection.getDataSet("Select * FROM m02Sales where vouchernumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "'", vpConnStr)
                        If RowCount(dsGst) > 0 Then
                            pUpdateTaxType = cls00Regional.String_Filter(GetDsValue(dsGst, "GST"))
                        Else
                            pUpdateTaxType = ""
                        End If
                    End If
            End Select
        Catch ex As Exception
            Throw New Exception("<z02Sales.pUpdateTaxType> " & ex.Message)
        End Try
    End Function

#Region "QUICK RECEIPT"

    ' pMpInvAmount(Code, Amount)
    Public Sub GenerateQuickReceipt(ByVal pMpInvAmount As Dictionary(Of Decimal, Decimal), ByVal pReceiptDate As String, ByVal pPaymentType As String, ByVal pBankID As String, ByVal pChequeRef As String,
                                    ByVal pChequeAmt As Decimal, ByVal pChequeCurrency As String, ByVal pComments As String, ByVal pBCIncludeBankCharge As Boolean, ByVal pBCIncludeGST As Boolean,
                                    ByVal pBankChargePct As Decimal, ByVal pBCRefType As String, Optional ByVal pPrintReceipt As Boolean = False,
                                    Optional ByVal pSourceRef As String = "")

        Dim ds02Sales As DataSet = cls00Connection.getDataSet("SELECT * FROM m02Sales WHERE Code In (" & String.Join(",", pMpInvAmount.Keys.ToArray()) & ")")
        If RowCount(ds02Sales) <= 0 Then Exit Sub

        Dim intSqlCode As Integer = cls02Recv.InitSqlCode("m02Recv", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
        If intSqlCode = 0 Then Exit Sub
        Dim recvCode As Integer = intSqlCode
        pPaymentType = cls00Regional.String_Filter(Strings.Left(pPaymentType, 20))
        pBankID = cls00Regional.String_Filter(Strings.Left(pBankID, 10))
        pChequeRef = cls00Regional.String_Filter(Strings.Left(pChequeRef, 20))
        Dim contactType As String = cls00Regional.String_Filter(Strings.Left(GetDsValue(ds02Sales, "ContactType"), 10))
        Dim custCode As String = cls00Regional.String_Filter(Strings.Left(GetDsValue(ds02Sales, "CustCode"), 25))
        Dim custName As String = cls00Regional.String_Filter(Strings.Left(GetDsValue(ds02Sales, "custName"), 100))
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
        If cls02bank.m02Bank_WithCalPeriod("RECV", "") = True Then
            recvVoucherNumber = cls00DocControl.DocControl_Add(cls02bank.Bank_Prefix("RECV", pBankID), vppDocWidthRecv, calendarPeriod)
        Else
            recvVoucherNumber = cls00DocControl.DocControl_Add2(cls02bank.Bank_Prefix("RECV", pBankID), vppDocWidthRecv)
        End If
        recvVoucherNumber = cls00Regional.String_Filter(recvVoucherNumber)
        Dim dsLength As New DataSet
        dsLength = pGetTableFields("m02Recv", vpConnStr)
        pComments = cls00Regional.String_Filter(Strings.Left(pComments, pGetFieldLength(dsLength, "Comments")))
        cls00Connection.UpdateData("update m02Recv " &
                                   " set Comments=N'" & pComments & "', " &
                                   " PostStatus='O',GLStatus='O',BankStatus='O', " &
                                   " VoucherNumber='" & recvVoucherNumber & "',  " &
                                   " CalendarPeriod='" & calendarPeriod & "', " &
                                   " GlPeriod='" & glPeriod & "', " &
                                   " ChequeCurrency='" & cls00Regional.String_Filter(pChequeCurrency) & "', " &
                                   " ExchangeRate=1,BankExchangeRate=1, " &
                                   " BaseAmount=" & pChequeAmt & ", " &
                                   " AppliedBase=" & pChequeAmt & ", " &
                                   " ReceiptDate= " & cls00Regional.String_SQLDate(pReceiptDate) & " , " &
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
                                   " ReceiptFromAcc='" & custName & "', " &
                                   " ReceiptFrom='" & custName & "', " &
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
            Dim desc As String = cls00Regional.String_Filter(Strings.Left(pChequeRef, 500))
            Dim ItemSubCode As String = ""

            Dim ds02SalesDet As DataSet = cls00Connection.getDataSet("SELECT * FROM m02SalesDet WHERE VoucherNumber='" & cls00Regional.String_Filter(GetDsValue(ds02Sales, "VoucherNumber", i)) & "' And SubCode='AGFC'")
            If RowCount(ds02SalesDet) > 0 Then
                ItemSubCode = "AGFC"
            End If
            ds02SalesDet.Clear()
            ds02SalesDet.Dispose()

            intSqlCode = cls02Recv.InitSqlCode("m02RecvDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            If intSqlCode = 0 Then Exit Sub
            Dim BalanceBase As Decimal = Val(pMpInvAmount(Val(GetDsValue(ds02Sales, "Code", i))))
            Dim Ledgername As String = cls02GL.COA_LedgerName(GetDsValue(ds02Sales, "LedgerCode", i), GetDsValue(ds02Sales, "SubLedgerCode", i))

            cls00Connection.UpdateData("UPDATE m02RecvDet
                                        SET VoucherNumber = '" & recvVoucherNumber & "'
                                           ,SubCode = 'ARIN'
                                           ,Sequence = '" & mdl02Account.mdl02RecvDet.m02Recv_GetNextSequence(recvVoucherNumber) & "'
                                           ,GST = '" & IIf(vppTaxCountry.ToUpper = "MALAYSIA", "MY_NA", "NA") & "'
                                           ,GstRate = 0
                                           ,Quantity = 1
                                           ,ExchangeRate = 1
                                           ,ExchangePL = 0
                                           ,GstOriginal = 0
                                           ,Gstbase = 0
                                           ,BalanceOriginal = 0
                                           ,BalanceBase = 0
                                           ,Description = '" & desc & "'
                                           ,RefType = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(ds02Sales, "VoucherNumber", i), 25)) & "'
                                           ,TaxBase = " & BalanceBase & "
                                           ,UnitOriginal = " & BalanceBase & "
                                           ,UnitBase = " & BalanceBase & "
                                           ,ValueOriginal = " & BalanceBase & "
                                           ,ValueBase = " & BalanceBase & "
                                           ,AppliedOriginal = " & BalanceBase & "
                                           ,AppliedBase = " & BalanceBase & "
                                           ,Currency = '" & cls00Regional.String_Filter(GetDsValue(ds02Sales, "Currency", i)) & "'
                                           ,EntryDate = GETDATE()
                                           ,LastAddEdit = GETDATE()
                                           ,LastAddEditStaff = '" & vpStaffId & "'
                                           ,Department = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(ds02Sales, "Department", i), 10)) & "'
                                           ,LedgerCode = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(ds02Sales, "LedgerCode", i), 10)) & "'
                                           ,ContactType = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(ds02Sales, "ContactType", i), 10)) & "'
                                           ,ProspectID = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(ds02Sales, "ProspectID", i), 25)) & "'
                                           ,CustCode = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(ds02Sales, "CustCode", i), 25)) & "'
                                           ,LedgerName = '" & Ledgername & "'
                                           ,ItemSubCode = '" & cls00Regional.String_Filter(Strings.Left(ItemSubCode, 25)) & "' where code=" & intSqlCode)

            LsInvoiceNumber = LsInvoiceNumber & GetDsValue(ds02Sales, "VoucherNumber", i) & ","
        Next

        If LsInvoiceNumber.Length > 0 Then LsInvoiceNumber = Strings.Left(LsInvoiceNumber, LsInvoiceNumber.Length - 1)

        Call GenerateRecvBankCharge(pReceiptDate, pPaymentType, recvVoucherNumber, LsInvoiceNumber, pChequeAmt, pBCIncludeBankCharge, pBCIncludeGST, pBankChargePct, pBCRefType, pBankID)

        If cls00Regional.Period_RVLOCK(calendarPeriod) = "Y" Then
            MsgBox(calendarPeriod & " is lock")
            Exit Sub
        End If

        Call cls00Common.pProcessNullFields("m02Recv", vpConnStr, "VoucherNumber='" & recvVoucherNumber & "'")
        Call DBSetNull2Zero("m02Recv", "VoucherNumber", recvVoucherNumber)
        Call cls00Common.pProcessNullFields("m02RecvDet", vpConnStr, "VoucherNumber='" & recvVoucherNumber & "'")
        Call DBSetNull2Zero("m02RecvDet", "VoucherNumber", recvVoucherNumber)
        Call cls02GL.UpdateHeader(recvVoucherNumber, "RECV")

        Call Global.Z02Recv.m02Recv_Update_NoPrompt(recvCode, False)

        If pPrintReceipt Then
            If MsgBox("Do you want to [PRINT] Receipt Voucher " & recvVoucherNumber & " ?", MsgBoxStyle.YesNo + MsgBoxStyle.DefaultButton2) = MsgBoxResult.Yes Then
                Call cls02Recv.Print_Recv(recvVoucherNumber)
            End If
        End If

    End Sub


    Public Sub GenerateQuickReceipt_WithDocu(ByVal pMpInvAmount As Dictionary(Of Decimal, Decimal),
                                             ByVal pReceiptDate As String, ByVal pPaymentType As String, ByVal pBankID As String, ByVal pChequeRef As String,
                                             ByVal pChequeAmt As Decimal, ByVal pChequeCurrency As String, ByVal pComments As String,
                                             ByVal pBCIncludeBankCharge As Boolean, ByVal pBCIncludeGST As Boolean,
                                             ByVal pBankChargePct As Decimal, ByVal pBCRefType As String, ByVal pPrintReceipt As Boolean,
                                             ByVal pDocuKey As z00DocuKey)

        Dim ds02Sales As DataSet = cls00Connection.getDataSet("SELECT * FROM m02Sales WHERE Code In (" & String.Join(",", pMpInvAmount.Keys.ToArray()) & ")")
        If RowCount(ds02Sales) <= 0 Then Exit Sub

        Dim intSqlCode As Integer = cls02Recv.InitSqlCode("m02Recv", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
        If intSqlCode = 0 Then Exit Sub

        Dim recvCode As Integer = intSqlCode

        pPaymentType = cls00Regional.String_Filter(Strings.Left(pPaymentType, 20))
        pBankID = cls00Regional.String_Filter(Strings.Left(pBankID, 10))
        pChequeRef = cls00Regional.String_Filter(Strings.Left(pChequeRef, 20))

        Dim contactType As String = cls00Regional.String_Filter(Strings.Left(GetDsValue(ds02Sales, "ContactType"), 10))
        Dim custCode As String = cls00Regional.String_Filter(Strings.Left(GetDsValue(ds02Sales, "CustCode"), 25))
        Dim custName As String = cls00Regional.String_Filter(Strings.Left(GetDsValue(ds02Sales, "custName"), 100))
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
        If cls02bank.m02Bank_WithCalPeriod("RECV", "") = True Then
            recvVoucherNumber = cls00DocControl.DocControl_Add(cls02bank.Bank_Prefix("RECV", pBankID), vppDocWidthRecv, calendarPeriod)
        Else
            recvVoucherNumber = cls00DocControl.DocControl_Add2(cls02bank.Bank_Prefix("RECV", pBankID), vppDocWidthRecv)
        End If
        recvVoucherNumber = cls00Regional.String_Filter(recvVoucherNumber)
        Dim dsLength As New DataSet
        dsLength = pGetTableFields("m02Recv", vpConnStr)
        pComments = cls00Regional.String_Filter(Strings.Left(pComments, pGetFieldLength(dsLength, "Comments")))
        cls00Connection.UpdateData("update m02Recv " &
                                   " set Comments=N'" & pComments & "', " &
                                   " PostStatus='O',GLStatus='O',BankStatus='O', " &
                                   " VoucherNumber='" & recvVoucherNumber & "',  " &
                                   " CalendarPeriod='" & calendarPeriod & "', " &
                                   " GlPeriod='" & glPeriod & "', " &
                                   " ChequeCurrency='" & cls00Regional.String_Filter(pChequeCurrency) & "', " &
                                   " ExchangeRate=1,BankExchangeRate=1, " &
                                   " BaseAmount=" & pChequeAmt & ", " &
                                   " AppliedBase=" & pChequeAmt & ", " &
                                   " ReceiptDate= " & cls00Regional.String_SQLDate(pReceiptDate) & " , " &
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
                                   " ReceiptFromAcc='" & custName & "', " &
                                   " ReceiptFrom='" & custName & "', " &
                                   " Addr1 = '" & cls00Regional.String_Filter(Addr1) & "', " &
                                   " Addr2 = '" & cls00Regional.String_Filter(Addr2) & "', " &
                                   " Addr3 = '" & cls00Regional.String_Filter(Addr3) & "', " &
                                   " Addr4 = '" & cls00Regional.String_Filter(Addr4) & "', " &
                                   " EntryDate=getdate(), " &
                                   " Location='" & cls03Staff.Staff_getWHlocation(vpStaffId) & "', " &
                                   " Branch='" & cls03Staff.Staff_getBranch(vpStaffId) & "', " &
                                   " LoginStaffBranch='" & cls03Staff.Staff_getBranch(vpStaffId) & "', " &
                                   " DocuType = '" & pDocuKey.DocuType & "' ," &
                                   " DocuID = '" & pDocuKey.DocuID & "' ," &
                                   " DocuCode = '" & pDocuKey.DocuCode & "' " &
                                   " where code=" & intSqlCode)

        Dim LsInvoiceNumber As String = ""

        For i = 0 To RowCount(ds02Sales) - 1
            Dim desc As String = cls00Regional.String_Filter(Strings.Left(pChequeRef, 500))
            Dim ItemSubCode As String = ""

            Dim ds02SalesDet As DataSet = cls00Connection.getDataSet("SELECT * FROM m02SalesDet WHERE VoucherNumber='" & cls00Regional.String_Filter(GetDsValue(ds02Sales, "VoucherNumber", i)) & "' And SubCode='AGFC'")
            If RowCount(ds02SalesDet) > 0 Then
                ItemSubCode = "AGFC"
            End If
            ds02SalesDet.Clear()
            ds02SalesDet.Dispose()

            intSqlCode = cls02Recv.InitSqlCode("m02RecvDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            If intSqlCode = 0 Then Exit Sub
            Dim BalanceBase As Decimal = Val(pMpInvAmount(Val(GetDsValue(ds02Sales, "Code", i))))

            cls00Connection.UpdateData("UPDATE m02RecvDet SET VoucherNumber='" & recvVoucherNumber & "', SubCode='ARIN',GST='" & IIf(vppTaxCountry.ToUpper = "MALAYSIA", "MY_NA", "NA") & "',GstRate=0,Quantity=1,ExchangeRate=1,ExchangePL=0,GstOriginal=0,Gstbase=0,BalanceOriginal=0,BalanceBase=0,Description ='" & desc & "',RefType='" & cls00Regional.String_Filter(Strings.Left(GetDsValue(ds02Sales, "VoucherNumber", i), 25)) & "' ,TaxBase=" & BalanceBase & ",UnitOriginal=" & BalanceBase & ",UnitBase=" & BalanceBase & ",ValueOriginal=" & BalanceBase & ",ValueBase=" & BalanceBase & ",AppliedOriginal=" & BalanceBase & ",AppliedBase=" & BalanceBase & ", Currency='" & cls00Regional.String_Filter(GetDsValue(ds02Sales, "Currency", i)) & "',LedgerCode='" & cls00Regional.String_Filter(Strings.Left(GetDsValue(ds02Sales, "LedgerCode", i), 10)) & "',ItemSubCode='" & cls00Regional.String_Filter(Strings.Left(ItemSubCode, 25)) & "' where code=" & intSqlCode)

            LsInvoiceNumber = LsInvoiceNumber & GetDsValue(ds02Sales, "VoucherNumber", i) & ","
        Next

        If LsInvoiceNumber.Length > 0 Then LsInvoiceNumber = Strings.Left(LsInvoiceNumber, LsInvoiceNumber.Length - 1)

        Call GenerateRecvBankCharge(pReceiptDate, pPaymentType, recvVoucherNumber, LsInvoiceNumber, pChequeAmt, pBCIncludeBankCharge, pBCIncludeGST, pBankChargePct, pBCRefType, pBankID)

        If cls00Regional.Period_RVLOCK(calendarPeriod) = "Y" Then
            MsgBox(calendarPeriod & " is lock")
            Exit Sub
        End If

        Call cls00Common.pProcessNullFields("m02Recv", vpConnStr, "VoucherNumber='" & recvVoucherNumber & "'")
        Call DBSetNull2Zero("m02Recv", "VoucherNumber", recvVoucherNumber)
        Call cls00Common.pProcessNullFields("m02RecvDet", vpConnStr, "VoucherNumber='" & recvVoucherNumber & "'")
        Call DBSetNull2Zero("m02RecvDet", "VoucherNumber", recvVoucherNumber)
        Call cls02GL.UpdateHeader(recvVoucherNumber, "RECV")

        Call cls02Recv.m02Recv_Update(recvCode, False, pDocuKey)

        If pPrintReceipt Then
            If MsgBox("Do you want to [PRINT] Receipt Voucher " & recvVoucherNumber & " ?", MsgBoxStyle.YesNo + MsgBoxStyle.DefaultButton2) = MsgBoxResult.Yes Then
                Call cls02Recv.Print_Recv(recvVoucherNumber)
            End If
        End If

    End Sub

    Public Sub GenerateRecvBankCharge(ByVal pReceiptDate As String, ByVal pPaymentType As String, ByVal pRecvNo As String, ByVal pInvoiceNo As String,
                                      ByVal pChequeAmt As Decimal, ByVal pBCIncludeBankCharge As Boolean, ByVal pBCIncludeGST As Boolean,
                                      ByVal pBankChargePct As Decimal, ByVal pBCRefType As String, ByVal bankID As String)

        If pBankChargePct <> 0 Then
            Dim DeductBankChargeFromRecv As Boolean = False
            Dim CustBankChargeGSTInc As Boolean = False
            Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m01SettleType WHERE SettleType='" & cls00Regional.String_Filter(pPaymentType) & "'")
            If RowCount(dsTmp) > 0 Then
                DeductBankChargeFromRecv = CBool(IIf(GetDsValue(dsTmp, "DeductBankChargeFromRecv") = "", False, GetDsValue(dsTmp, "DeductBankChargeFromRecv")))
                CustBankChargeGSTInc = CBool(IIf(GetDsValue(dsTmp, "CustBankChargeGSTInc") = "", False, GetDsValue(dsTmp, "CustBankChargeGSTInc")))
            End If
            dsTmp.Clear()
            dsTmp.Dispose()

            If DeductBankChargeFromRecv Then
                If pBCIncludeBankCharge Then
                    Call pAddRecvDetByBankChargeToBank(pRecvNo, pChequeAmt, pBCIncludeBankCharge, pBCIncludeGST, pInvoiceNo, pReceiptDate, pPaymentType, bankID)
                Else
                    Call pAddRecvDetByBankChargeFromCustomer(pRecvNo, pBCRefType, pChequeAmt, pBankChargePct, pBCIncludeBankCharge, pBCIncludeGST, pInvoiceNo, pReceiptDate, CustBankChargeGSTInc, pPaymentType, bankID)
                End If
            Else
                Call pAddRecvDetByBankChargeFromCustomer(pRecvNo, pBCRefType, pChequeAmt, pBankChargePct, True, pBCIncludeGST, pInvoiceNo, pReceiptDate, CustBankChargeGSTInc, pPaymentType, bankID)
            End If
        End If

        cls00Connection.UpdateData("UPDATE m02Recv SET AppliedBase=(SELECT SUM(AppliedBase) FROM m02RecvDet WHERE VoucherNumber='" & cls00Regional.String_Filter(pRecvNo) & "') WHERE VoucherNumber='" & cls00Regional.String_Filter(pRecvNo) & "'")
        cls00Connection.UpdateData("UPDATE m02Recv SET BankAmount=AppliedBase, BaseAmount=AppliedBase, ChequeAmount=AppliedBase/BankExchangeRate WHERE VoucherNumber='" & cls00Regional.String_Filter(pRecvNo) & "'")

    End Sub

    Private Sub pAddRecvDetByBankChargeFromCustomer(ByVal pVoucherNumber As String, ByVal pRefMonitor As String, ByVal pChequeAmount As Decimal, ByVal pBankChargePct As Decimal,
                                        ByVal pIncludeBankCharge As Boolean, ByVal pIncludeGST As Boolean, ByVal pInvoiceNo As String, ByVal pReceiptDate As String,
                                        ByVal pCustBankChargeGSTInc As Boolean, ByVal paymentType As String, ByVal bankID As String)
        Dim intSqlCode As Integer = cls02Recv.InitSqlCode("m02RecvDet", "RefType", "StaffId", vpStaffId, vpConnStr)
        If DBSetNull2Zero("m02RecvDet", "code", intSqlCode) = False Then MsgBox("SET NUMBERIC ERROR !")

        Dim conn As New SqlConnection(vpConnStr)

        Dim vLedgerCode As String = "", vSubLedgerCode As String = "", vUnitMs As String = "", vDesc1 As String = "", vCurrency As String = "", vGST As String = ""
        Dim vGSTRate As Decimal = 0
        Dim vQuantity As Decimal = 0
        Dim vUnitOriginal As Decimal = pGetBankChargeAmount(pChequeAmount, pBankChargePct, pIncludeBankCharge)
        Dim vValueOriginal As Decimal = 0, vGstOriginal As Decimal = 0, vAppliedOriginal As Decimal = 0

        Dim strSql As String = "SELECT A.*, " &
                       "B.LedgerName " &
                       "FROM m02RefMonitor A LEFT OUTER JOIN " &
                       "m02ChartOfAccounts B ON " &
                       "A.LedgerCode = B.LedgerCode AND " &
                       "A.SubLedgerCode = B.SubLedgerCode WHERE 1=1 And RefType='" & cls00Regional.String_Filter(pRefMonitor) & "'"
        Dim dsRefMon As DataSet = cls00Connection.getDataSet(strSql)
        If RowCount(dsRefMon) > 0 Then
            vSubLedgerCode = GetDsValue(dsRefMon, "SubLedgerCode")
            vLedgerCode = GetDsValue(dsRefMon, "LedgerCode")

            vCurrency = GetDsValue(dsRefMon, "Currency")
            vUnitMs = GetDsValue(dsRefMon, "UnitMeasure")
            vGST = GetDsValue(dsRefMon, "GST")
            vGSTRate = Val(GetDsValue(dsRefMon, "GSTRate"))
        End If

        dsRefMon.Clear()
        dsRefMon.Dispose()

        vDesc1 = "Collect Bank Charges From Customer - For Invoice [" & pInvoiceNo & "]"

        vQuantity = 1
        If pCustBankChargeGSTInc Then
            vAppliedOriginal = cls00Regional.Number_Round(vUnitOriginal * vQuantity, 2)
            vGstOriginal = cls00Regional.Number_Round(vAppliedOriginal * vGSTRate / (100 + vGSTRate), 2)
            vValueOriginal = cls00Regional.Number_Round(vAppliedOriginal - vGstOriginal, 2)
        Else
            vValueOriginal = cls00Regional.Number_Round(vUnitOriginal * vQuantity, 2)
            vGstOriginal = cls00Regional.Number_Round(vValueOriginal * vGSTRate / 100, 2)
            vAppliedOriginal = cls00Regional.Number_Round(vValueOriginal + vGstOriginal, 2)
        End If

        Try
            strSql = " UPDATE m02RecvDet SET " &
                        " VoucherNumber =@txtDVoucherNumber, " &
                        " SubCode=@txtDSubCode," &
                        " RefType =@txtDRefType, " &
                        " Sequence =@txtSequence, " &
                        " LedgerCode=@txtDLedgerCode , " &
                        " SubLedgerCode=@txtDSubLedgerCode , " &
                        " LedgerName=@txtDLedgerName , " &
                        " Gst=@txtDGst , " &
                        " GstRate=@txtDGstRate , " &
                        " Quantity=@txtDQuantity , " &
                        " UnitMs =@txtDUnitMs, " &
                        " Description =@txtDDescription, " &
                        " ExchangeRate=@txtDExchangeRate , " &
                        " TaxBase =@txtDTaxBase, " &
                        " Currency=@txtDOriginalCurrency , " &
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
                        " subUnitOriginal =@vDsubUnitOriginal  ," &
                        " subValueOriginal =@vDsubValueOriginal  ," &
                        " SubGSTOriginal  =@vDSubGSTOriginal   ," &
                        " SubUnitBase  =@vDSubUnitBase   ," &
                        " subValueBase  =@vDsubValueBase   ," &
                        " subGSTBase  =@vDsubGSTBase   ," &
                        " subTaxBase  =@vDsubTaxBase ," &
                        " IsBankCharge  =1 ," &
                        " STAFFID  =@vSTAFFID ," &
                        " EntryDate  =@vEntryDate ," &
                        " LastAddEdit  =@vLastAddEdit," &
                        " LastAddEditStaff  =@vLastAddEditStaff " &
                        " WHERE Code =@Code "

            ' Establish Connection
            conn.Open()

            Dim dsFieldLength As New DataSet
            dsFieldLength = pGetTableFields("m02RecvDet", vpConnStr)

            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            ' Add Parameters
            cmdSql.Parameters.Add(New SqlParameter("@txtDVoucherNumber", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDRefType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtSequence", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDLedgerName", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGst", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGstRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDQuantity", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDUnitMs", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDDescription", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDExchangeRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDTaxBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDOriginalCurrency", SqlDbType.NVarChar))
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
            cmdSql.Parameters.Add(New SqlParameter("@vDsubUnitOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubValueOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDSubGSTOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDSubUnitBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubValueBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubGSTBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubTaxBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vSTAFFID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vEntryDate", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@vLastAddEdit", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@vLastAddEditStaff", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal))

            ' Set Parameter 
            cmdSql.Parameters("@txtDVoucherNumber").Value = Strings.Left(pVoucherNumber, pGetFieldLength(dsFieldLength, "VoucherNumber"))
            cmdSql.Parameters("@txtDSubCode").Value = Strings.Left("DIST", pGetFieldLength(dsFieldLength, "SubCode"))
            cmdSql.Parameters("@txtDRefType").Value = Strings.Left(pRefMonitor, pGetFieldLength(dsFieldLength, "RefType"))
            cmdSql.Parameters("@txtSequence").Value = Strings.Left(mdl02Account.mdl02RecvDet.m02Recv_GetNextSequence(pVoucherNumber), pGetFieldLength(dsFieldLength, "Sequence"))
            cmdSql.Parameters("@txtDLedgerCode").Value = Strings.Left(vLedgerCode, pGetFieldLength(dsFieldLength, "LedgerCode"))
            cmdSql.Parameters("@txtDSubLedgerCode").Value = Strings.Left(vSubLedgerCode, pGetFieldLength(dsFieldLength, "SubLedgerCode"))
            cmdSql.Parameters("@txtDLedgerName").Value = Strings.Left(cls02COA.COA_LedgerName(vLedgerCode, vSubLedgerCode), pGetFieldLength(dsFieldLength, "LedgerName"))
            cmdSql.Parameters("@txtDGst").Value = Strings.Left(vGST, pGetFieldLength(dsFieldLength, "Gst"))
            cmdSql.Parameters("@txtDGstRate").Value = vGSTRate
            cmdSql.Parameters("@txtDQuantity").Value = vQuantity
            cmdSql.Parameters("@txtDUnitMs").Value = Strings.Left(vUnitMs, pGetFieldLength(dsFieldLength, "UnitMs"))
            cmdSql.Parameters("@txtDDescription").Value = Strings.Left(vDesc1, pGetFieldLength(dsFieldLength, "Description"))
            cmdSql.Parameters("@txtDExchangeRate").Value = 1
            cmdSql.Parameters("@txtDTaxBase").Value = vValueOriginal
            cmdSql.Parameters("@txtDOriginalCurrency").Value = Strings.Left(vCurrency, pGetFieldLength(dsFieldLength, "Currency"))
            cmdSql.Parameters("@txtDUnitOriginal").Value = vUnitOriginal
            cmdSql.Parameters("@txtDUnitBase").Value = vUnitOriginal
            cmdSql.Parameters("@txtDGstOriginal").Value = vGstOriginal
            cmdSql.Parameters("@txtDGstBase").Value = vGstOriginal
            cmdSql.Parameters("@txtDValueOriginal").Value = vValueOriginal
            cmdSql.Parameters("@txtDValueBase").Value = vValueOriginal
            cmdSql.Parameters("@txtDAppliedOriginal").Value = vAppliedOriginal
            cmdSql.Parameters("@txtDAppliedBase").Value = vAppliedOriginal
            cmdSql.Parameters("@txtDBalanceOriginal").Value = vAppliedOriginal
            cmdSql.Parameters("@txtDBalancebase").Value = vAppliedOriginal

            If cls07Parameter.Parameter_Retrieve("IAF-ACTIVATE") = "Y" Then
                cmdSql.Parameters("@vDsubUnitOriginal").Value = vUnitOriginal
                cmdSql.Parameters("@vDsubValueOriginal").Value = vValueOriginal
                cmdSql.Parameters("@vDSubGSTOriginal").Value = vGstOriginal
                cmdSql.Parameters("@vDSubUnitBase").Value = vUnitOriginal
                cmdSql.Parameters("@vDsubValueBase").Value = vValueOriginal
                cmdSql.Parameters("@vDsubGSTBase").Value = vGstOriginal
                cmdSql.Parameters("@vDsubTaxBase").Value = vValueOriginal
            Else
                cmdSql.Parameters("@vDsubUnitOriginal").Value = 0
                cmdSql.Parameters("@vDsubValueOriginal").Value = 0
                cmdSql.Parameters("@vDSubGSTOriginal").Value = 0
                cmdSql.Parameters("@vDSubUnitBase").Value = 0
                cmdSql.Parameters("@vDsubValueBase").Value = 0
                cmdSql.Parameters("@vDsubGSTBase").Value = 0
                cmdSql.Parameters("@vDsubTaxBase").Value = 0
            End If

            cmdSql.Parameters("@vSTAFFID").Value = Strings.Left(cls00Regional.Nothing_toString(vpStaffId), pGetFieldLength(dsFieldLength, "STAFFID"))
            cmdSql.Parameters("@vEntryDate").Value = Now
            cmdSql.Parameters("@vLastAddEdit").Value = Now
            cmdSql.Parameters("@vLastAddEditstaff").Value = cls00Regional.Nothing_toString(vpStaffId)
            cmdSql.Parameters("@Code").Value = intSqlCode

            ' Execute Query
            cmdSql.ExecuteNonQuery()
            Call cls00Common.pProcessNullFields("m02RecvDet", vpConnStr, "code=" & intSqlCode)

            If Not pIncludeBankCharge Then
                Call pAddRecvDetByBankChargeToBank(pVoucherNumber, pChequeAmount + vAppliedOriginal, pIncludeBankCharge, pIncludeGST, pInvoiceNo, pReceiptDate, paymentType, bankID)
            End If

        Catch ex As Exception
            MsgBox("<f18SalesInvSett.pSqlAddDetRecord> " & ex.Message)
        Finally
            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        End Try
    End Sub

    Private Sub pAddRecvDetByBankChargeToBank(ByVal pVoucherNumber As String, ByVal pTotalPayAmount As Decimal, ByVal pIncludeBankCharge As Boolean, ByVal pIncludeGST As Boolean, ByVal pInvoiceNo As String,
                                              ByVal pReceiptDate As String, ByVal paymentType As String, ByVal bankID As String)

        Dim refMonitorForBank As String = "", bankChargePctForBank As Decimal = 0
        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT RefMonitorForBank, BankChargePctForBank FROM m01SettleCharges WHERE SettleType='" & cls00Regional.String_Filter(paymentType) & "' And BankID='" & cls00Regional.String_Filter(bankID) & "'
                                                             And AmountFrom<=" & pTotalPayAmount & " And AmountTo>=" & pTotalPayAmount & "")
            If RowCount(dsTmp) > 0 Then
                refMonitorForBank = GetDsValue(dsTmp, "RefMonitorForBank")
                bankChargePctForBank = Val(GetDsValue(dsTmp, "BankChargePctForBank"))
            End If
        End Using


        Dim intSqlCode As Integer = cls02Recv.InitSqlCode("m02RecvDet", "RefType", "StaffId", vpStaffId, vpConnStr)
        If DBSetNull2Zero("m02RecvDet", "code", intSqlCode) = False Then MsgBox("SET NUMBERIC ERROR !")

        Dim conn As New SqlConnection(vpConnStr)

        Dim vLedgerCode As String = "", vSubLedgerCode As String = "", vUnitMs As String = "", vDesc1 As String = "", vCurrency As String = "", vGST As String = ""
        Dim vGSTRate As Decimal = 0
        Dim vQuantity As Decimal = 0
        Dim vUnitOriginal As Decimal = pGetBankChargeAmount(pTotalPayAmount, bankChargePctForBank, pIncludeBankCharge)
        Dim vValueOriginal As Decimal = 0, vGstOriginal As Decimal = 0

        Dim BCGstRate As Decimal = 0, BCGstAmount As Decimal = 0

        Dim strSql As String = "SELECT A.*, " &
                       "B.LedgerName " &
                       "FROM m02RefMonitor A LEFT OUTER JOIN " &
                       "m02ChartOfAccounts B ON " &
                       "A.LedgerCode = B.LedgerCode AND " &
                       "A.SubLedgerCode = B.SubLedgerCode WHERE 1=1 And RefType='" & cls00Regional.String_Filter(refMonitorForBank) & "'"
        Dim dsRefMon As DataSet = cls00Connection.getDataSet(strSql)
        If RowCount(dsRefMon) > 0 Then
            vSubLedgerCode = GetDsValue(dsRefMon, "SubLedgerCode")
            vLedgerCode = GetDsValue(dsRefMon, "LedgerCode")

            vCurrency = GetDsValue(dsRefMon, "Currency")
            vUnitMs = GetDsValue(dsRefMon, "UnitMeasure")
            BCGstRate = Val(GetDsValue(dsRefMon, "GSTRate"))
        End If

        dsRefMon.Clear()
        dsRefMon.Dispose()

        vDesc1 = "Bank Charges - For Invoice [" & pInvoiceNo & "]"

        If vppTaxCountry.ToUpper = "SINGAPORE" AndAlso vGST.Trim = "" Then
            vGST = "NA"

        ElseIf vppTaxCountry.ToUpper = "MALAYSIA" AndAlso vGST.Trim = "" Then
            vGST = "MY_NA"
        End If
        vGSTRate = 0

        vQuantity = -1
        vValueOriginal = vUnitOriginal * vQuantity
        vGstOriginal = vValueOriginal * vGSTRate / 100

        If pIncludeGST Then
            BCGstAmount = vUnitOriginal * vQuantity * BCGstRate / (100 + BCGstRate)
        Else
            BCGstAmount = vUnitOriginal * vQuantity * BCGstRate / 100
        End If

        Try
            strSql = " UPDATE m02RecvDet SET " &
                        " VoucherNumber =@txtDVoucherNumber, " &
                        " SubCode=@txtDSubCode," &
                        " RefType =@txtDRefType, " &
                        " Sequence =@txtSequence, " &
                        " LedgerCode=@txtDLedgerCode , " &
                        " SubLedgerCode=@txtDSubLedgerCode , " &
                        " LedgerName=@txtDLedgerName , " &
                        " Gst=@txtDGst , " &
                        " GstRate=@txtDGstRate , " &
                        " Quantity=@txtDQuantity , " &
                        " UnitMs =@txtDUnitMs, " &
                        " Description =@txtDDescription, " &
                        " ExchangeRate=@txtDExchangeRate , " &
                        " TaxBase =@txtDTaxBase, " &
                        " Currency=@txtDOriginalCurrency , " &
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
                        " subUnitOriginal =@vDsubUnitOriginal  ," &
                        " subValueOriginal =@vDsubValueOriginal  ," &
                        " SubGSTOriginal  =@vDSubGSTOriginal   ," &
                        " SubUnitBase  =@vDSubUnitBase   ," &
                        " subValueBase  =@vDsubValueBase   ," &
                        " subGSTBase  =@vDsubGSTBase   ," &
                        " subTaxBase  =@vDsubTaxBase ," &
                        " IsBankCharge  =1 ," &
                        " STAFFID  =@vSTAFFID ," &
                        " EntryDate  =@vEntryDate ," &
                        " LastAddEdit  =@vLastAddEdit," &
                        " LastAddEditStaff  =@vLastAddEditStaff " &
                        " WHERE Code =@Code "

            ' Establish Connection
            conn.Open()

            Dim dsFieldLength As New DataSet
            dsFieldLength = pGetTableFields("m02RecvDet", vpConnStr)

            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            ' Add Parameters
            cmdSql.Parameters.Add(New SqlParameter("@txtDVoucherNumber", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDRefType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtSequence", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDLedgerName", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGst", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGstRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDQuantity", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDUnitMs", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDDescription", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDExchangeRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDTaxBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDOriginalCurrency", SqlDbType.NVarChar))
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
            cmdSql.Parameters.Add(New SqlParameter("@vDsubUnitOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubValueOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDSubGSTOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDSubUnitBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubValueBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubGSTBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubTaxBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vSTAFFID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vEntryDate", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@vLastAddEdit", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@vLastAddEditStaff", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal))

            ' Set Parameter 
            cmdSql.Parameters("@txtDVoucherNumber").Value = Strings.Left(pVoucherNumber, pGetFieldLength(dsFieldLength, "VoucherNumber"))
            cmdSql.Parameters("@txtDSubCode").Value = Strings.Left("DIST", pGetFieldLength(dsFieldLength, "SubCode"))
            cmdSql.Parameters("@txtDRefType").Value = Strings.Left(refMonitorForBank, pGetFieldLength(dsFieldLength, "RefType"))
            cmdSql.Parameters("@txtSequence").Value = Strings.Left(mdl02Account.mdl02RecvDet.m02Recv_GetNextSequence(pVoucherNumber), pGetFieldLength(dsFieldLength, "Sequence"))
            cmdSql.Parameters("@txtDLedgerCode").Value = Strings.Left(vLedgerCode, pGetFieldLength(dsFieldLength, "LedgerCode"))
            cmdSql.Parameters("@txtDSubLedgerCode").Value = Strings.Left(vSubLedgerCode, pGetFieldLength(dsFieldLength, "SubLedgerCode"))
            cmdSql.Parameters("@txtDLedgerName").Value = Strings.Left(cls02COA.COA_LedgerName(vLedgerCode, vSubLedgerCode), pGetFieldLength(dsFieldLength, "LedgerName"))
            cmdSql.Parameters("@txtDGst").Value = Strings.Left(vGST, pGetFieldLength(dsFieldLength, "Gst"))
            cmdSql.Parameters("@txtDGstRate").Value = vGSTRate
            cmdSql.Parameters("@txtDQuantity").Value = vQuantity
            cmdSql.Parameters("@txtDUnitMs").Value = Strings.Left(vUnitMs, pGetFieldLength(dsFieldLength, "UnitMs"))
            cmdSql.Parameters("@txtDDescription").Value = Strings.Left(vDesc1, pGetFieldLength(dsFieldLength, "Description"))
            cmdSql.Parameters("@txtDExchangeRate").Value = 1
            cmdSql.Parameters("@txtDTaxBase").Value = vValueOriginal
            cmdSql.Parameters("@txtDOriginalCurrency").Value = Strings.Left(vCurrency, pGetFieldLength(dsFieldLength, "Currency"))
            cmdSql.Parameters("@txtDUnitOriginal").Value = vUnitOriginal
            cmdSql.Parameters("@txtDUnitBase").Value = vUnitOriginal
            cmdSql.Parameters("@txtDGstOriginal").Value = vGstOriginal
            cmdSql.Parameters("@txtDGstBase").Value = vGstOriginal
            cmdSql.Parameters("@txtDValueOriginal").Value = vValueOriginal
            cmdSql.Parameters("@txtDValueBase").Value = vValueOriginal
            cmdSql.Parameters("@txtDAppliedOriginal").Value = vValueOriginal
            cmdSql.Parameters("@txtDAppliedBase").Value = vValueOriginal
            cmdSql.Parameters("@txtDBalanceOriginal").Value = vValueOriginal
            cmdSql.Parameters("@txtDBalancebase").Value = vValueOriginal

            If cls07Parameter.Parameter_Retrieve("IAF-ACTIVATE") = "Y" Then
                cmdSql.Parameters("@vDsubUnitOriginal").Value = vUnitOriginal
                cmdSql.Parameters("@vDsubValueOriginal").Value = vValueOriginal
                cmdSql.Parameters("@vDSubGSTOriginal").Value = vGstOriginal
                cmdSql.Parameters("@vDSubUnitBase").Value = vUnitOriginal
                cmdSql.Parameters("@vDsubValueBase").Value = vValueOriginal
                cmdSql.Parameters("@vDsubGSTBase").Value = vGstOriginal
                cmdSql.Parameters("@vDsubTaxBase").Value = vValueOriginal
            Else
                cmdSql.Parameters("@vDsubUnitOriginal").Value = 0
                cmdSql.Parameters("@vDsubValueOriginal").Value = 0
                cmdSql.Parameters("@vDSubGSTOriginal").Value = 0
                cmdSql.Parameters("@vDSubUnitBase").Value = 0
                cmdSql.Parameters("@vDsubValueBase").Value = 0
                cmdSql.Parameters("@vDsubGSTBase").Value = 0
                cmdSql.Parameters("@vDsubTaxBase").Value = 0
            End If

            cmdSql.Parameters("@vSTAFFID").Value = Strings.Left(cls00Regional.Nothing_toString(vpStaffId), pGetFieldLength(dsFieldLength, "STAFFID"))
            cmdSql.Parameters("@vEntryDate").Value = Now
            cmdSql.Parameters("@vLastAddEdit").Value = Now
            cmdSql.Parameters("@vLastAddEditstaff").Value = cls00Regional.Nothing_toString(vpStaffId)
            cmdSql.Parameters("@Code").Value = intSqlCode

            ' Execute Query
            cmdSql.ExecuteNonQuery()
            Call cls00Common.pProcessNullFields("m02RecvDet", vpConnStr, "code=" & intSqlCode)

            If Not pIncludeGST Then
                Call pAddRecvDetByBankChargeGST(pVoucherNumber, refMonitorForBank, Math.Abs(vValueOriginal), pInvoiceNo)
                '    Call pGeneratePayment(pReceiptDate, refMonitorForBank, BCGstAmount, pInvoiceNo, pVoucherNumber)
                'Else
                '    Call pGeneratePayment(pReceiptDate, refMonitorForBank, BCGstAmount, pInvoiceNo, pVoucherNumber)
            End If

        Catch ex As Exception
            MsgBox("<f18SalesInvSett.pSqlAddDetRecord> " & ex.Message)
        Finally
            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        End Try
    End Sub

    Private Sub pAddRecvDetByBankChargeGST(ByVal pVoucherNumber As String, ByVal pRefMonitor As String, ByVal pBankChargeAmount As Decimal, ByVal pInvoiceNo As String)
        Dim intSqlCode As Integer = cls02Recv.InitSqlCode("m02RecvDet", "RefType", "StaffId", vpStaffId, vpConnStr)
        If DBSetNull2Zero("m02RecvDet", "code", intSqlCode) = False Then MsgBox("SET NUMBERIC ERROR !")

        Dim conn As New SqlConnection(vpConnStr)

        Dim vLedgerCode As String = "", vSubLedgerCode As String = "", vUnitMs As String = "", vDesc1 As String = "", vCurrency As String = "", vGST As String = ""
        Dim vGSTRate As Decimal = 0
        Dim vQuantity As Decimal = 0
        Dim vUnitOriginal As Decimal = 0
        Dim vValueOriginal As Decimal = 0, vGstOriginal As Decimal = 0

        Dim strSql As String = "SELECT A.*, " &
                       "B.LedgerName " &
                       "FROM m02RefMonitor A LEFT OUTER JOIN " &
                       "m02ChartOfAccounts B ON " &
                       "A.LedgerCode = B.LedgerCode AND " &
                       "A.SubLedgerCode = B.SubLedgerCode WHERE 1=1 And RefType='" & cls00Regional.String_Filter(pRefMonitor) & "'"
        Dim dsRefMon As DataSet = cls00Connection.getDataSet(strSql)
        If RowCount(dsRefMon) > 0 Then
            vSubLedgerCode = GetDsValue(dsRefMon, "SubLedgerCode")
            vLedgerCode = GetDsValue(dsRefMon, "LedgerCode")

            vCurrency = GetDsValue(dsRefMon, "Currency")
            vUnitMs = GetDsValue(dsRefMon, "UnitMeasure")
            vUnitOriginal = pGetBankChargeGSTAmount(pBankChargeAmount, Val(GetDsValue(dsRefMon, "GSTRate")))
        End If

        dsRefMon.Clear()
        dsRefMon.Dispose()

        If vUnitOriginal = 0 Then Exit Sub

        If vppTaxCountry.ToUpper = "SINGAPORE" Then
            vGST = "NA"
            vGSTRate = 0
        ElseIf vppTaxCountry.ToUpper = "MALAYSIA" Then
            vGST = "MY_NA"
            vGSTRate = 0
        End If

        vDesc1 = "Bank Charges GST - For Invoice [" & pInvoiceNo & "]"

        vQuantity = -1
        vValueOriginal = vUnitOriginal * vQuantity
        vGstOriginal = 0

        Try
            strSql = " UPDATE m02RecvDet SET " &
                        " VoucherNumber =@txtDVoucherNumber, " &
                        " SubCode=@txtDSubCode," &
                        " RefType =@txtDRefType, " &
                        " LedgerCode=@txtDLedgerCode , " &
                        " SubLedgerCode=@txtDSubLedgerCode , " &
                        " LedgerName=@txtDLedgerName , " &
                        " Gst=@txtDGst , " &
                        " GstRate=@txtDGstRate , " &
                        " Quantity=@txtDQuantity , " &
                        " UnitMs =@txtDUnitMs, " &
                        " Description =@txtDDescription, " &
                        " ExchangeRate=@txtDExchangeRate , " &
                        " TaxBase =@txtDTaxBase, " &
                        " Currency=@txtDOriginalCurrency , " &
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
                        " subUnitOriginal =@vDsubUnitOriginal  ," &
                        " subValueOriginal =@vDsubValueOriginal  ," &
                        " SubGSTOriginal  =@vDSubGSTOriginal   ," &
                        " SubUnitBase  =@vDSubUnitBase   ," &
                        " subValueBase  =@vDsubValueBase   ," &
                        " subGSTBase  =@vDsubGSTBase   ," &
                        " subTaxBase  =@vDsubTaxBase ," &
                        " IsBankCharge  =1 ," &
                        " STAFFID  =@vSTAFFID ," &
                        " EntryDate  =@vEntryDate ," &
                        " LastAddEdit  =@vLastAddEdit," &
                        " LastAddEditStaff  =@vLastAddEditStaff " &
                        " WHERE Code =@Code "

            ' Establish Connection
            conn.Open()

            Dim dsFieldLength As New DataSet
            dsFieldLength = pGetTableFields("m02RecvDet", vpConnStr)

            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            ' Add Parameters
            cmdSql.Parameters.Add(New SqlParameter("@txtDVoucherNumber", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDRefType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDLedgerName", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGst", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGstRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDQuantity", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDUnitMs", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDDescription", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDExchangeRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDTaxBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDOriginalCurrency", SqlDbType.NVarChar))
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
            cmdSql.Parameters.Add(New SqlParameter("@vDsubUnitOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubValueOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDSubGSTOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDSubUnitBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubValueBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubGSTBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubTaxBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vSTAFFID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vEntryDate", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@vLastAddEdit", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@vLastAddEditStaff", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal))

            ' Set Parameter 
            cmdSql.Parameters("@txtDVoucherNumber").Value = Strings.Left(pVoucherNumber, pGetFieldLength(dsFieldLength, "VoucherNumber"))
            cmdSql.Parameters("@txtDSubCode").Value = Strings.Left("DIST", pGetFieldLength(dsFieldLength, "SubCode"))
            cmdSql.Parameters("@txtDRefType").Value = Strings.Left(pRefMonitor, pGetFieldLength(dsFieldLength, "RefType"))
            cmdSql.Parameters("@txtDLedgerCode").Value = Strings.Left(vLedgerCode, pGetFieldLength(dsFieldLength, "LedgerCode"))
            cmdSql.Parameters("@txtDSubLedgerCode").Value = Strings.Left(vSubLedgerCode, pGetFieldLength(dsFieldLength, "SubLedgerCode"))
            cmdSql.Parameters("@txtDLedgerName").Value = Strings.Left(cls02COA.COA_LedgerName(vLedgerCode, vSubLedgerCode), pGetFieldLength(dsFieldLength, "LedgerName"))
            cmdSql.Parameters("@txtDGst").Value = Strings.Left(vGST, pGetFieldLength(dsFieldLength, "Gst"))
            cmdSql.Parameters("@txtDGstRate").Value = vGSTRate
            cmdSql.Parameters("@txtDQuantity").Value = vQuantity
            cmdSql.Parameters("@txtDUnitMs").Value = Strings.Left(vUnitMs, pGetFieldLength(dsFieldLength, "UnitMs"))
            cmdSql.Parameters("@txtDDescription").Value = Strings.Left(vDesc1, pGetFieldLength(dsFieldLength, "Description"))
            cmdSql.Parameters("@txtDExchangeRate").Value = 1
            cmdSql.Parameters("@txtDTaxBase").Value = vValueOriginal
            cmdSql.Parameters("@txtDOriginalCurrency").Value = Strings.Left(vCurrency, pGetFieldLength(dsFieldLength, "Currency"))
            cmdSql.Parameters("@txtDUnitOriginal").Value = vUnitOriginal
            cmdSql.Parameters("@txtDUnitBase").Value = vUnitOriginal
            cmdSql.Parameters("@txtDGstOriginal").Value = vGstOriginal
            cmdSql.Parameters("@txtDGstBase").Value = vGstOriginal
            cmdSql.Parameters("@txtDValueOriginal").Value = vValueOriginal
            cmdSql.Parameters("@txtDValueBase").Value = vValueOriginal
            cmdSql.Parameters("@txtDAppliedOriginal").Value = vValueOriginal
            cmdSql.Parameters("@txtDAppliedBase").Value = vValueOriginal
            cmdSql.Parameters("@txtDBalanceOriginal").Value = vValueOriginal
            cmdSql.Parameters("@txtDBalancebase").Value = vValueOriginal

            If cls07Parameter.Parameter_Retrieve("IAF-ACTIVATE") = "Y" Then
                cmdSql.Parameters("@vDsubUnitOriginal").Value = vUnitOriginal
                cmdSql.Parameters("@vDsubValueOriginal").Value = vValueOriginal
                cmdSql.Parameters("@vDSubGSTOriginal").Value = vGstOriginal
                cmdSql.Parameters("@vDSubUnitBase").Value = vUnitOriginal
                cmdSql.Parameters("@vDsubValueBase").Value = vValueOriginal
                cmdSql.Parameters("@vDsubGSTBase").Value = vGstOriginal
                cmdSql.Parameters("@vDsubTaxBase").Value = vValueOriginal
            Else
                cmdSql.Parameters("@vDsubUnitOriginal").Value = 0
                cmdSql.Parameters("@vDsubValueOriginal").Value = 0
                cmdSql.Parameters("@vDSubGSTOriginal").Value = 0
                cmdSql.Parameters("@vDSubUnitBase").Value = 0
                cmdSql.Parameters("@vDsubValueBase").Value = 0
                cmdSql.Parameters("@vDsubGSTBase").Value = 0
                cmdSql.Parameters("@vDsubTaxBase").Value = 0
            End If

            cmdSql.Parameters("@vSTAFFID").Value = Strings.Left(cls00Regional.Nothing_toString(vpStaffId), pGetFieldLength(dsFieldLength, "STAFFID"))
            cmdSql.Parameters("@vEntryDate").Value = Now
            cmdSql.Parameters("@vLastAddEdit").Value = Now
            cmdSql.Parameters("@vLastAddEditstaff").Value = cls00Regional.Nothing_toString(vpStaffId)
            cmdSql.Parameters("@Code").Value = intSqlCode

            ' Execute Query
            cmdSql.ExecuteNonQuery()
            Call cls00Common.pProcessNullFields("m02RecvDet", vpConnStr, "code=" & intSqlCode)

        Catch ex As Exception
            MsgBox("<f18SalesInvSett.pSqlAddDetRecord> " & ex.Message)
        Finally
            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        End Try
    End Sub

    Private Function pGeneratePayment(ByVal pPaymentDate As String, ByVal pBankCharge As String,
                                      ByVal pBankChrgGstAmt As Decimal, ByVal pInvVoucherNumber As String,
                                      ByVal pRecvVoucherNumber As String) As String
        pGeneratePayment = ""

        Dim ds As New DataSet
        ds = cls00Connection.getDataSet("select * from m02Sales where VoucherNumber='" & cls00Regional.String_Filter(pInvVoucherNumber) & "'")
        If RowCount(ds) <= 0 Then Exit Function

        Dim paymentDate, paymentType, bankID, chequeRef As String, chequeAmt As Decimal, PayvChequeAmt As Decimal
        paymentDate = pPaymentDate
        paymentType = vppContraPayvPayType
        bankID = vppContraPayvBankID
        chequeRef = vppContraPayvRef
        chequeAmt = 0
        PayvChequeAmt = 0

        Dim intSqlCode As Integer = cls02Payv.InitSqlCode("m02Payv", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
        If intSqlCode = 0 Then Exit Function
        Dim PayvCode As Integer = intSqlCode
        paymentType = cls00Regional.String_Filter(Strings.Left(paymentType, 20))
        bankID = cls00Regional.String_Filter(Strings.Left(bankID, 10))
        chequeRef = cls00Regional.String_Filter(Strings.Left(chequeRef, 20))
        Dim contactType As String = cls00Regional.String_Filter(Strings.Left(GetDsValue(ds, "ContactType"), 10))
        Dim custCode As String = cls00Regional.String_Filter(Strings.Left(GetDsValue(ds, "CustCode"), 25))
        Dim custName As String = cls00Regional.String_Filter(Strings.Left(GetDsValue(ds, "custName"), 100))
        Dim calendarPeriod As String = ""
        Dim glPeriod As String = ""
        Dim Comments As String = cls00Regional.String_Filter("Bank Charge GST For [" & pInvVoucherNumber & "]")
        Dim strChequeCurrency As String = "S$"

        If bankID.Trim <> "" Then
            strChequeCurrency = cls00Common.pGetFiledValue("m02Bank", "Currency", "BankID", bankID, vpConnStr)
        End If

        If vppPeriodCurrent = "" Then
            calendarPeriod = cls00Regional.Period_Calendar(paymentDate)
        Else
            calendarPeriod = vppPeriodCurrent
        End If
        If calendarPeriod <> "" Then glPeriod = cls00Regional.Period_Accounting(calendarPeriod)

        Dim PayvVoucherNumber As String = ""
        If cls02bank.m02Bank_WithCalPeriod("PAYV", "") = True Then
            PayvVoucherNumber = cls00DocControl.DocControl_Add(cls02bank.Bank_Prefix("PAYV", bankID), vppDocWidthPayv, calendarPeriod)
        Else
            PayvVoucherNumber = cls00DocControl.DocControl_Add2(cls02bank.Bank_Prefix("PAYV", bankID), vppDocWidthPayv)
        End If
        PayvVoucherNumber = cls00Regional.String_Filter(PayvVoucherNumber)
        cls00Connection.UpdateData("update m02Payv set PostStatus='O',GLStatus='O',BankStatus='O',VoucherNumber='" & PayvVoucherNumber & "', RefRecvNo='" & pRecvVoucherNumber & "', CalendarPeriod='" & calendarPeriod & "',GlPeriod='" & glPeriod & "',ChequeCurrency='" & strChequeCurrency & "',ExchangeRate=1,BankExchangeRate=1,BaseAmount=" & PayvChequeAmt & ",AppliedBase=" & PayvChequeAmt & ",PaymentDate= " & cls00Regional.String_SQLDate(paymentDate) & " ,ChequeDate= " & cls00Regional.String_SQLDate(paymentDate) & " ,PaymentType='" & paymentType & "',BankId='" & bankID & "',Cheque='" & chequeRef & "',ChequeAmount=" & PayvChequeAmt & ",BankAmount=" & PayvChequeAmt & ",ContactTypeAcc='" & contactType & "',ContactType='" & contactType & "',CustomerCodeAcc='" & custCode & "',CustomerCode='" & custCode & "',PaymentToAcc='" & custName & "',PaymentTo='" & custName & "',Comments='" & Comments & "'       where code=" & intSqlCode)
        Dim desc As String = cls00Regional.String_Filter(Strings.Left(chequeRef, 500))

        Call pAddPayvDetByBankChargeGST(PayvVoucherNumber, pBankCharge, pBankChrgGstAmt, pInvVoucherNumber)
        Call pAddPayvDetByBankChargeOffsetGST(PayvVoucherNumber, pBankCharge, pBankChrgGstAmt, pInvVoucherNumber)

        If cls00Regional.Period_RVLOCK(calendarPeriod) = "Y" Then
            MsgBox(calendarPeriod & " is lock")
            Exit Function
        End If
        ds.Dispose()

        Call cls02GL.UpdateHeader(PayvVoucherNumber, "PAYV")
        Call Global.z02Payv.M02PAYV_UPDATE(intSqlCode, False)

        pGeneratePayment = PayvCode
    End Function

    Private Sub pAddPayvDetByBankChargeGST(ByVal pVoucherNumber As String, ByVal pRefMonitor As String, ByVal pUnitOriginal As Decimal, ByVal pInvVoucherNumber As String)
        Dim intSqlCode As Integer = cls02Payv.InitSqlCode("m02PayvDet", "RefType", "StaffId", vpStaffId, vpConnStr)
        If DBSetNull2Zero("m02PayvDet", "code", intSqlCode) = False Then MsgBox("SET NUMBERIC ERROR !")

        Dim conn As New SqlConnection(vpConnStr)

        Dim vLedgerCode As String = "", vSubLedgerCode As String = "", vUnitMs As String = "", vDesc1 As String = "", vCurrency As String = "", vGST As String = ""
        Dim vGSTRate As Decimal = 0
        Dim vQuantity As Decimal = 0
        Dim vUnitOriginal As Decimal = Math.Abs(pUnitOriginal) * -1
        Dim vValueOriginal As Decimal = 0, vGstOriginal As Decimal = 0

        Dim strSql As String = "SELECT A.*, " &
                       "B.LedgerName " &
                       "FROM m02RefMonitor A LEFT OUTER JOIN " &
                       "m02ChartOfAccounts B ON " &
                       "A.LedgerCode = B.LedgerCode AND " &
                       "A.SubLedgerCode = B.SubLedgerCode WHERE 1=1 And RefType='" & cls00Regional.String_Filter(pRefMonitor) & "'"
        Dim dsRefMon As DataSet = cls00Connection.getDataSet(strSql)
        If RowCount(dsRefMon) > 0 Then
            vSubLedgerCode = GetDsValue(dsRefMon, "SubLedgerCode")
            vLedgerCode = GetDsValue(dsRefMon, "LedgerCode")

            vCurrency = GetDsValue(dsRefMon, "Currency")
            vUnitMs = GetDsValue(dsRefMon, "UnitMeasure")
        End If

        dsRefMon.Clear()
        dsRefMon.Dispose()

        If vppTaxCountry.ToUpper = "SINGAPORE" Then
            vGST = "NA"
            vGSTRate = 0
        ElseIf vppTaxCountry.ToUpper = "MALAYSIA" Then
            vGST = "MY_NA"
            vGSTRate = 0
        End If
        vDesc1 = "Bank Charge GST For [" & pInvVoucherNumber & "]"

        vQuantity = 1
        vValueOriginal = vUnitOriginal * vQuantity
        vGstOriginal = 0

        Try
            strSql = " UPDATE m02PayvDet SET " &
                        " VoucherNumber =@txtDVoucherNumber, " &
                        " SubCode=@txtDSubCode," &
                        " RefType =@txtDRefType, " &
                        " LedgerCode=@txtDLedgerCode , " &
                        " SubLedgerCode=@txtDSubLedgerCode , " &
                        " LedgerName=@txtDLedgerName , " &
                        " Gst=@txtDGst , " &
                        " GstRate=@txtDGstRate , " &
                        " Quantity=@txtDQuantity , " &
                        " UnitMs =@txtDUnitMs, " &
                        " Description =@txtDDescription, " &
                        " ExchangeRate=@txtDExchangeRate , " &
                        " TaxBase =@txtDTaxBase, " &
                        " Currency=@txtDOriginalCurrency , " &
                        " UnitOriginal=@txtDUnitOriginal , " &
                        " UnitBase=@txtDUnitBase , " &
                        " GstOriginal=@txtDGstOriginal , " &
                        " GstBase=@txtDGstBase , " &
                        " ValueOriginal=@txtDValueOriginal , " &
                        " ValueBase =@txtDValueBase, " &
                        " AppliedOriginal =@txtDAppliedOriginal, " &
                        " AppliedBase=@txtDAppliedBase , " &
                        " subUnitOriginal =@vDsubUnitOriginal  ," &
                        " subValueOriginal =@vDsubValueOriginal  ," &
                        " SubGSTOriginal  =@vDSubGSTOriginal   ," &
                        " SubUnitBase  =@vDSubUnitBase   ," &
                        " subValueBase  =@vDsubValueBase   ," &
                        " subGSTBase  =@vDsubGSTBase   ," &
                        " subTaxBase  =@vDsubTaxBase ," &
                        " STAFFID  =@vSTAFFID ," &
                        " EntryDate  =@vEntryDate ," &
                        " LastAddEdit  =@vLastAddEdit," &
                        " LastAddEditStaff  =@vLastAddEditStaff " &
                        " WHERE Code =@Code "

            ' Establish Connection
            conn.Open()

            Dim dsFieldLength As New DataSet
            dsFieldLength = pGetTableFields("m02PayvDet", vpConnStr)

            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            ' Add Parameters
            cmdSql.Parameters.Add(New SqlParameter("@txtDVoucherNumber", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDRefType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDLedgerName", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGst", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGstRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDQuantity", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDUnitMs", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDDescription", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDExchangeRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDTaxBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDOriginalCurrency", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDUnitOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDUnitBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGstOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGstBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDValueOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDValueBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDAppliedOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDAppliedBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubUnitOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubValueOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDSubGSTOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDSubUnitBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubValueBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubGSTBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubTaxBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vSTAFFID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vEntryDate", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@vLastAddEdit", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@vLastAddEditStaff", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal))

            ' Set Parameter 
            cmdSql.Parameters("@txtDVoucherNumber").Value = Strings.Left(pVoucherNumber, pGetFieldLength(dsFieldLength, "VoucherNumber"))
            cmdSql.Parameters("@txtDSubCode").Value = Strings.Left("DIST", pGetFieldLength(dsFieldLength, "SubCode"))
            cmdSql.Parameters("@txtDRefType").Value = Strings.Left(pRefMonitor, pGetFieldLength(dsFieldLength, "RefType"))
            cmdSql.Parameters("@txtDLedgerCode").Value = Strings.Left(vLedgerCode, pGetFieldLength(dsFieldLength, "LedgerCode"))
            cmdSql.Parameters("@txtDSubLedgerCode").Value = Strings.Left(vSubLedgerCode, pGetFieldLength(dsFieldLength, "SubLedgerCode"))
            cmdSql.Parameters("@txtDLedgerName").Value = Strings.Left(cls02COA.COA_LedgerName(vLedgerCode, vSubLedgerCode), pGetFieldLength(dsFieldLength, "LedgerName"))
            cmdSql.Parameters("@txtDGst").Value = Strings.Left(vGST, pGetFieldLength(dsFieldLength, "Gst"))
            cmdSql.Parameters("@txtDGstRate").Value = vGSTRate
            cmdSql.Parameters("@txtDQuantity").Value = vQuantity
            cmdSql.Parameters("@txtDUnitMs").Value = Strings.Left(vUnitMs, pGetFieldLength(dsFieldLength, "UnitMs"))
            cmdSql.Parameters("@txtDDescription").Value = Strings.Left(vDesc1, pGetFieldLength(dsFieldLength, "Description"))
            cmdSql.Parameters("@txtDExchangeRate").Value = 1
            cmdSql.Parameters("@txtDTaxBase").Value = vValueOriginal
            cmdSql.Parameters("@txtDOriginalCurrency").Value = Strings.Left(vCurrency, pGetFieldLength(dsFieldLength, "Currency"))
            cmdSql.Parameters("@txtDUnitOriginal").Value = vUnitOriginal
            cmdSql.Parameters("@txtDUnitBase").Value = vUnitOriginal
            cmdSql.Parameters("@txtDGstOriginal").Value = vGstOriginal
            cmdSql.Parameters("@txtDGstBase").Value = vGstOriginal
            cmdSql.Parameters("@txtDValueOriginal").Value = vValueOriginal
            cmdSql.Parameters("@txtDValueBase").Value = vValueOriginal
            cmdSql.Parameters("@txtDAppliedOriginal").Value = vValueOriginal
            cmdSql.Parameters("@txtDAppliedBase").Value = vValueOriginal

            If cls07Parameter.Parameter_Retrieve("IAF-ACTIVATE") = "Y" Then
                cmdSql.Parameters("@vDsubUnitOriginal").Value = vUnitOriginal
                cmdSql.Parameters("@vDsubValueOriginal").Value = vValueOriginal
                cmdSql.Parameters("@vDSubGSTOriginal").Value = vGstOriginal
                cmdSql.Parameters("@vDSubUnitBase").Value = vUnitOriginal
                cmdSql.Parameters("@vDsubValueBase").Value = vValueOriginal
                cmdSql.Parameters("@vDsubGSTBase").Value = vGstOriginal
                cmdSql.Parameters("@vDsubTaxBase").Value = vValueOriginal
            Else
                cmdSql.Parameters("@vDsubUnitOriginal").Value = 0
                cmdSql.Parameters("@vDsubValueOriginal").Value = 0
                cmdSql.Parameters("@vDSubGSTOriginal").Value = 0
                cmdSql.Parameters("@vDSubUnitBase").Value = 0
                cmdSql.Parameters("@vDsubValueBase").Value = 0
                cmdSql.Parameters("@vDsubGSTBase").Value = 0
                cmdSql.Parameters("@vDsubTaxBase").Value = 0
            End If

            cmdSql.Parameters("@vSTAFFID").Value = Strings.Left(cls00Regional.Nothing_toString(vpStaffId), pGetFieldLength(dsFieldLength, "STAFFID"))
            cmdSql.Parameters("@vEntryDate").Value = Now
            cmdSql.Parameters("@vLastAddEdit").Value = Now
            cmdSql.Parameters("@vLastAddEditstaff").Value = cls00Regional.Nothing_toString(vpStaffId)
            cmdSql.Parameters("@Code").Value = intSqlCode

            ' Execute Query
            cmdSql.ExecuteNonQuery()
            Call cls00Common.pProcessNullFields("m02PayvDet", vpConnStr, "code=" & intSqlCode)
        Catch ex As Exception
            MsgBox("<f18SalesInvSett.pSqlAddDetRecord> " & ex.Message)
        Finally
            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        End Try
    End Sub

    Private Sub pAddPayvDetByBankChargeOffsetGST(ByVal pVoucherNumber As String, ByVal pRefMonitor As String, ByVal pUnitOriginal As Decimal, ByVal pInvVoucherNumber As String)
        Dim intSqlCode As Integer = cls02Payv.InitSqlCode("m02PayvDet", "RefType", "StaffId", vpStaffId, vpConnStr)
        If DBSetNull2Zero("m02PayvDet", "code", intSqlCode) = False Then MsgBox("SET NUMBERIC ERROR !")

        Dim conn As New SqlConnection(vpConnStr)

        Dim vLedgerCode As String = "", vSubLedgerCode As String = "", vUnitMs As String = "", vDesc1 As String = "", vCurrency As String = "", vGST As String = ""
        Dim vGSTRate As Decimal = 0, vTaxBase As Decimal = 0
        Dim vQuantity As Decimal = 0
        Dim vUnitOriginal As Decimal = 0
        Dim vValueOriginal As Decimal = 0, vGstOriginal As Decimal = 0

        Dim strSql As String = "SELECT A.*, " &
                       "B.LedgerName " &
                       "FROM m02RefMonitor A LEFT OUTER JOIN " &
                       "m02ChartOfAccounts B ON " &
                       "A.LedgerCode = B.LedgerCode AND " &
                       "A.SubLedgerCode = B.SubLedgerCode WHERE 1=1 And RefType='" & cls00Regional.String_Filter(pRefMonitor) & "'"
        Dim dsRefMon As DataSet = cls00Connection.getDataSet(strSql)
        If RowCount(dsRefMon) > 0 Then
            vSubLedgerCode = GetDsValue(dsRefMon, "SubLedgerCode")
            vLedgerCode = GetDsValue(dsRefMon, "LedgerCode")

            vCurrency = GetDsValue(dsRefMon, "Currency")
            vUnitMs = GetDsValue(dsRefMon, "UnitMeasure")
        End If

        dsRefMon.Clear()
        dsRefMon.Dispose()

        If vppTaxCountry.ToUpper = "SINGAPORE" Then
            vGST = "TX"
            If cls00Common.pGetSqlCode("m01TaxType", "TaxType", vGST, vpConnStr) = 0 Then vGST = "SR"
            vGSTRate = 7
        ElseIf vppTaxCountry.ToUpper = "MALAYSIA" Then
            vGST = "MY_TX"
            vGSTRate = 6
        End If
        vDesc1 = "Bank Charge GST For [" & pInvVoucherNumber & "]"

        vQuantity = 1
        vValueOriginal = vUnitOriginal * vQuantity
        vGstOriginal = Math.Abs(pUnitOriginal)
        If vGSTRate <> 0 Then
            vTaxBase = vGstOriginal * 100 / vGSTRate
        End If

        Try
            strSql = " UPDATE m02PayvDet SET " &
                        " VoucherNumber =@txtDVoucherNumber, " &
                        " SubCode=@txtDSubCode," &
                        " RefType =@txtDRefType, " &
                        " LedgerCode=@txtDLedgerCode , " &
                        " SubLedgerCode=@txtDSubLedgerCode , " &
                        " LedgerName=@txtDLedgerName , " &
                        " Gst=@txtDGst , " &
                        " GstRate=@txtDGstRate , " &
                        " Quantity=@txtDQuantity , " &
                        " UnitMs =@txtDUnitMs, " &
                        " Description =@txtDDescription, " &
                        " ExchangeRate=@txtDExchangeRate , " &
                        " TaxBase =@txtDTaxBase, " &
                        " Currency=@txtDOriginalCurrency , " &
                        " UnitOriginal=@txtDUnitOriginal , " &
                        " UnitBase=@txtDUnitBase , " &
                        " GstOriginal=@txtDGstOriginal , " &
                        " GstBase=@txtDGstBase , " &
                        " ValueOriginal=@txtDValueOriginal , " &
                        " ValueBase =@txtDValueBase, " &
                        " AppliedOriginal =@txtDAppliedOriginal, " &
                        " AppliedBase=@txtDAppliedBase , " &
                        " subUnitOriginal =@vDsubUnitOriginal  ," &
                        " subValueOriginal =@vDsubValueOriginal  ," &
                        " SubGSTOriginal  =@vDSubGSTOriginal   ," &
                        " SubUnitBase  =@vDSubUnitBase   ," &
                        " subValueBase  =@vDsubValueBase   ," &
                        " subGSTBase  =@vDsubGSTBase   ," &
                        " subTaxBase  =@vDsubTaxBase ," &
                        " STAFFID  =@vSTAFFID ," &
                        " EntryDate  =@vEntryDate ," &
                        " LastAddEdit  =@vLastAddEdit," &
                        " LastAddEditStaff  =@vLastAddEditStaff " &
                        " WHERE Code =@Code "

            ' Establish Connection
            conn.Open()

            Dim dsFieldLength As New DataSet
            dsFieldLength = pGetTableFields("m02PayvDet", vpConnStr)

            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            ' Add Parameters
            cmdSql.Parameters.Add(New SqlParameter("@txtDVoucherNumber", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDRefType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDLedgerName", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGst", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGstRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDQuantity", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDUnitMs", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDDescription", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDExchangeRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDTaxBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDOriginalCurrency", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDUnitOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDUnitBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGstOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGstBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDValueOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDValueBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDAppliedOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDAppliedBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubUnitOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubValueOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDSubGSTOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDSubUnitBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubValueBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubGSTBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDsubTaxBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vSTAFFID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vEntryDate", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@vLastAddEdit", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@vLastAddEditStaff", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal))

            ' Set Parameter 
            cmdSql.Parameters("@txtDVoucherNumber").Value = Strings.Left(pVoucherNumber, pGetFieldLength(dsFieldLength, "VoucherNumber"))
            cmdSql.Parameters("@txtDSubCode").Value = Strings.Left("DIST", pGetFieldLength(dsFieldLength, "SubCode"))
            cmdSql.Parameters("@txtDRefType").Value = Strings.Left(pRefMonitor, pGetFieldLength(dsFieldLength, "RefType"))
            cmdSql.Parameters("@txtDLedgerCode").Value = Strings.Left(vLedgerCode, pGetFieldLength(dsFieldLength, "LedgerCode"))
            cmdSql.Parameters("@txtDSubLedgerCode").Value = Strings.Left(vSubLedgerCode, pGetFieldLength(dsFieldLength, "SubLedgerCode"))
            cmdSql.Parameters("@txtDLedgerName").Value = Strings.Left(cls02COA.COA_LedgerName(vLedgerCode, vSubLedgerCode), pGetFieldLength(dsFieldLength, "LedgerName"))
            cmdSql.Parameters("@txtDGst").Value = Strings.Left(vGST, pGetFieldLength(dsFieldLength, "Gst"))
            cmdSql.Parameters("@txtDGstRate").Value = vGSTRate
            cmdSql.Parameters("@txtDQuantity").Value = vQuantity
            cmdSql.Parameters("@txtDUnitMs").Value = Strings.Left(vUnitMs, pGetFieldLength(dsFieldLength, "UnitMs"))
            cmdSql.Parameters("@txtDDescription").Value = Strings.Left(vDesc1, pGetFieldLength(dsFieldLength, "Description"))
            cmdSql.Parameters("@txtDExchangeRate").Value = 1
            cmdSql.Parameters("@txtDTaxBase").Value = vTaxBase
            cmdSql.Parameters("@txtDOriginalCurrency").Value = Strings.Left(vCurrency, pGetFieldLength(dsFieldLength, "Currency"))
            cmdSql.Parameters("@txtDUnitOriginal").Value = vUnitOriginal
            cmdSql.Parameters("@txtDUnitBase").Value = vUnitOriginal
            cmdSql.Parameters("@txtDGstOriginal").Value = vGstOriginal
            cmdSql.Parameters("@txtDGstBase").Value = vGstOriginal
            cmdSql.Parameters("@txtDValueOriginal").Value = vValueOriginal
            cmdSql.Parameters("@txtDValueBase").Value = vValueOriginal
            cmdSql.Parameters("@txtDAppliedOriginal").Value = vValueOriginal
            cmdSql.Parameters("@txtDAppliedBase").Value = vValueOriginal

            If cls07Parameter.Parameter_Retrieve("IAF-ACTIVATE") = "Y" Then
                cmdSql.Parameters("@vDsubUnitOriginal").Value = vUnitOriginal
                cmdSql.Parameters("@vDsubValueOriginal").Value = vValueOriginal
                cmdSql.Parameters("@vDSubGSTOriginal").Value = vGstOriginal
                cmdSql.Parameters("@vDSubUnitBase").Value = vUnitOriginal
                cmdSql.Parameters("@vDsubValueBase").Value = vValueOriginal
                cmdSql.Parameters("@vDsubGSTBase").Value = vGstOriginal
                cmdSql.Parameters("@vDsubTaxBase").Value = vValueOriginal
            Else
                cmdSql.Parameters("@vDsubUnitOriginal").Value = 0
                cmdSql.Parameters("@vDsubValueOriginal").Value = 0
                cmdSql.Parameters("@vDSubGSTOriginal").Value = 0
                cmdSql.Parameters("@vDSubUnitBase").Value = 0
                cmdSql.Parameters("@vDsubValueBase").Value = 0
                cmdSql.Parameters("@vDsubGSTBase").Value = 0
                cmdSql.Parameters("@vDsubTaxBase").Value = 0
            End If

            cmdSql.Parameters("@vSTAFFID").Value = Strings.Left(cls00Regional.Nothing_toString(vpStaffId), pGetFieldLength(dsFieldLength, "STAFFID"))
            cmdSql.Parameters("@vEntryDate").Value = Now
            cmdSql.Parameters("@vLastAddEdit").Value = Now
            cmdSql.Parameters("@vLastAddEditstaff").Value = cls00Regional.Nothing_toString(vpStaffId)
            cmdSql.Parameters("@Code").Value = intSqlCode

            ' Execute Query
            cmdSql.ExecuteNonQuery()
            Call cls00Common.pProcessNullFields("m02PayvDet", vpConnStr, "code=" & intSqlCode)
        Catch ex As Exception
            MsgBox("<f18SalesInvSett.pSqlAddDetRecord> " & ex.Message)
        Finally
            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        End Try
    End Sub

    Private Function pGetBankChargeAmount(ByVal pChequeAmount As Decimal, ByVal pBankChargePct As Decimal, ByVal pIncludeBankCharge As Boolean) As Decimal
        pGetBankChargeAmount = 0

        pGetBankChargeAmount = pChequeAmount * pBankChargePct / 100

    End Function

    Private Function pGetBankChargeGSTAmount(ByVal pBankChargeAmount As Decimal, ByVal pGSTRate As Decimal) As Decimal
        pGetBankChargeGSTAmount = 0

        pGetBankChargeGSTAmount = pBankChargeAmount * pGSTRate / 100
    End Function

    Public Sub pUpdateCNSTCKCostValue(pStockID As String, pVoucherNumber As String)
        Dim strSql As String = ""
        pStockID = cls00Regional.String_Filter(pStockID)


        Using chkDs = cls00Connection.getDataSet("Select SourceRef , ManualSlsCost From m02SalesDet where VoucherNumber = '" & pVoucherNumber & "' and RefType = '" & pStockID & "'")
            If RowCount(chkDs) > 0 Then
                If GetDsValue(chkDs, "ManualSlsCost") = "Y" Then Exit Sub
                If GetDsValue(chkDs, "SourceRef") <> "" Then
                    strSql = "Select avgCost From m02SalesDet where VoucherNumber = '" & GetDsValue(chkDs, "SourceRef") & "' and Reftype = '" & pStockID & "' "

                    Using ds = cls00Connection.getDataSet(strSql)
                        If RowCount(ds) > 0 Then
                            strSql = " Update m02SalesDet set CostValue=" & Format2Value(GetDsValue(ds, "AvgCost")) & "  * Quantity " &
                                 " , AvgCost = " & Format2Value(GetDsValue(ds, "AvgCost")) & "  where VoucherNumber='" & pVoucherNumber & "' 
                                And RefType='" & pStockID & "' "
                            cls00Connection.UpdateData(strSql)
                        End If
                    End Using

                Else

                    If cls14Stock.m14Stock_Onhand(pStockID) = 0 Then
                        strSql = "Select Top 1 B.AvgCost from m02Sales A inner Join m02SalesDet B on A.VoucherNumber=B.VoucherNumber where A.DocType='ARIN' And A.PostStatus='P' 
                            And B.RefType='" & pStockID & "' And A.SalesDate<=(Select SalesDate From m02sales where VoucherNumber='" & pVoucherNumber & "') Order By A.SalesDate Desc,B.Code Desc"

                        Using ds = cls00Connection.getDataSet(strSql)
                            If RowCount(ds) > 0 Then
                                strSql = " Update m02SalesDet set CostValue=" & Format2Value(GetDsValue(ds, "AvgCost")) & "  * Quantity " &
                                         " , AvgCost = " & Format2Value(GetDsValue(ds, "AvgCost")) & "  where VoucherNumber='" & pVoucherNumber & "' 
                                And RefType='" & pStockID & "' And isnull(CostValue,0)=0"
                                cls00Connection.UpdateData(strSql)
                            End If
                        End Using

                    End If
                End If

            End If
        End Using
    End Sub

    Public Sub GetRelatedRECV_JRNV(ByVal voucherNumber As String, ByVal newLedgerCode As String, ByVal newSubLedgerCode As String,
                                   ByRef lsRecv As List(Of String), ByRef lsJrnv As List(Of String),
                                   ByRef lsRecvGL As List(Of String), ByRef lsJrnvGL As List(Of String))

        lsRecv.Clear()
        lsJrnv.Clear()

        lsRecvGL.Clear()
        lsJrnvGL.Clear()

        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT A.GlStatus, B.LedgerCode, B.SubLedgerCode, A.VoucherNumber FROM m02Recv A INNER JOIN m02RecvDet B ON A.VoucherNumber=B.VoucherNumber WHERE B.RefType='" & cls00Regional.String_Filter(voucherNumber) & "' And B.SubCode='ARIN'")
            For Each r As DataRow In dsTmp.Tables(0).Rows
                If Not newLedgerCode.Equals(r("LedgerCode")) OrElse Not newSubLedgerCode.Equals(cls00Regional.Nothing_toString(r("SubLedgerCode"))) Then
                    lsRecv.Add(r("VoucherNumber"))
                    If r("GlStatus").Equals("G") Then
                        lsRecvGL.Add(r("VoucherNumber"))
                    End If
                End If
            Next
        End Using

        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT A.GlStatus, B.LedgerCode, B.SubLedgerCode, A.VoucherNumber FROM m02Jrnv A INNER JOIN m02JrnvDet B ON A.VoucherNumber=B.VoucherNumber WHERE B.RefType='" & cls00Regional.String_Filter(voucherNumber) & "' And B.Sub='ARIN'")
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

#End Region

#Region "DOCU COLUMNS USED"

    Public Function BatchReverse(ByVal docuType As String, ByVal docuID As String, ByVal docuSubType As String, ByVal docuSubID As String, ByVal isPrompt As Boolean, ByRef lsVoucherNumber As List(Of String)) As Boolean

        Dim sbCondition As New System.Text.StringBuilder
        If Not docuType.Equals(String.Empty) Then
            sbCondition.Append(" AND DocuType='" & cls00Regional.String_Filter(docuType) & "'")
        End If

        If Not docuID.Equals(String.Empty) Then
            sbCondition.Append(" AND DocuID='" & cls00Regional.String_Filter(docuID) & "'")
        End If

        If Not docuSubType.Equals(String.Empty) Then
            sbCondition.Append(" AND DocuSubType='" & cls00Regional.String_Filter(docuSubType) & "'")
        End If

        If Not docuSubID.Equals(String.Empty) Then
            sbCondition.Append(" AND DocuSubID='" & cls00Regional.String_Filter(docuSubID) & "'")
        End If

        If sbCondition.ToString().Equals(String.Empty) Then
            If isPrompt Then MsgBox("No input Condition")
            Throw New Exception("Batch Reverse no Condition")
        End If

        Dim lsReverseCode As New List(Of Decimal)
        lsVoucherNumber.Clear()

        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT Code, VoucherNumber, PostStatus FROM m02Sales WHERE PostStatus IN ('O', 'P')" & sbCondition.ToString())
            For Each r As DataRow In dsTmp.Tables(0).Rows
                If r("PostStatus").ToString().Equals("P") Then
                    lsReverseCode.Add(Val(r("Code")))
                    lsVoucherNumber.Add(r("VoucherNumber").ToString())
                Else
                    cls00Connection.UpdateData("UPDATE m02Sales SET PostStatus='V' WHERE CODE=" & Val(r("Code")))
                End If
            Next
        End Using

        For Each code As Decimal In lsReverseCode
            Dim isReverseSuccess As Boolean = False
            Global.z02Sales.M02SALES_REVERSE(code, False, isReverseSuccess, New z00DocuKey(docuID, docuType))
            If isReverseSuccess Then
                cls00Connection.UpdateData("UPDATE m02Sales SET PostStatus='V' WHERE CODE=" & code)
            Else
                Return False
            End If
        Next

        Return True

    End Function

    Public Function IsReversable(ByVal docuType As String, ByVal docuID As String, ByVal isPrompt As Boolean) As Boolean

        Dim lsCode As New List(Of Decimal)

        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT CODE FROM m02Sales WHERE DocuType='" & cls00Regional.String_Filter(docuType) & "' AND DocuID='" & cls00Regional.String_Filter(docuID) & "' AND PostStatus='P'")
            For Each r As DataRow In dsTmp.Tables(0).Rows
                lsCode.Add(Val(r("CODE")))
            Next
        End Using

        Return IsReversable(lsCode, isPrompt)
    End Function

    Public Function IsReversable(ByVal lsCode As List(Of Decimal), ByVal isPrompt As Boolean) As Boolean
        For Each code As Decimal In lsCode
            If Not IsReversable(code, isPrompt) Then Return False
        Next

        Return True
    End Function

    Public Function IsReversable(ByVal code As Decimal, ByVal isPrompt As Boolean) As Boolean
        IsReversable = False

        Dim voucherNumber As String = ""
        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT PostStatus, GlStatus, VoucherNumber, CalendarPeriod FROM m02Sales WHERE Code=" & code)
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

        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT A.VoucherNumber FROM m02Recv A INNER JOIN m02RecvDet B ON A.VoucherNumber=B.VoucherNumber 
                                                             WHERE B.SubCode='ARIN' And B.RefType='" & cls00Regional.String_Filter(voucherNumber) & "' And A.PostStatus='P'")
            If RowCount(dsTmp) > 0 Then
                If isPrompt Then MsgBox("Already has Receipt: " & GetDsValue(dsTmp, "VoucherNumber"))
                Exit Function
            End If
        End Using

        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT A.VoucherNumber FROM m02Jrnv A INNER JOIN m02JrnvDet B ON A.VoucherNumber=B.VoucherNumber 
                                                             WHERE B.Sub='ARIN' And B.RefType='" & cls00Regional.String_Filter(voucherNumber) & "' And A.PostStatus='P'")
            If RowCount(dsTmp) > 0 Then
                If isPrompt Then MsgBox("Already has Journal: " & GetDsValue(dsTmp, "VoucherNumber"))
                Exit Function
            End If
        End Using

        IsReversable = True
    End Function

    Public Function IsUpdatable(ByVal salesDate As Date, ByVal isPrompt As Boolean) As Boolean
        IsUpdatable = False

        If cls00Regional.Period_ARLock(cls00Regional.Period_Calendar(salesDate)) = "Y" Then
            If isPrompt Then MsgBox("This Calendar Period is LOCKED for AMEND!")
            Exit Function
        End If

        IsUpdatable = True
    End Function

    Public Function GetUnpostVoucherNumber(ByVal docuType As String, ByVal docuID As String, ByVal docuSubType As String, ByVal docuSubID As String) As List(Of String)

        Dim lsVoucherNumber As New List(Of String)

        Dim sbCondition As New System.Text.StringBuilder
        If Not docuType.Equals(String.Empty) Then
            sbCondition.Append(" AND DocuType='" & cls00Regional.String_Filter(docuType) & "'")
        End If

        If Not docuID.Equals(String.Empty) Then
            sbCondition.Append(" AND DocuID='" & cls00Regional.String_Filter(docuID) & "'")
        End If

        If Not docuSubType.Equals(String.Empty) Then
            sbCondition.Append(" AND DocuSubType='" & cls00Regional.String_Filter(docuSubType) & "'")
        End If

        If Not docuSubID.Equals(String.Empty) Then
            sbCondition.Append(" AND DocuSubID='" & cls00Regional.String_Filter(docuSubID) & "'")
        End If

        If sbCondition.ToString().Equals(String.Empty) Then
            Return lsVoucherNumber
        End If

        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT VoucherNumber FROM m02Sales WHERE PostStatus IN ('O', 'V')" & sbCondition.ToString())
            For Each r As DataRow In dsTmp.Tables(0).Rows
                lsVoucherNumber.Add(r("VoucherNumber").ToString())
            Next
        End Using

        Return lsVoucherNumber

    End Function

#End Region
    Public Sub pSales_Detail_Insert(ByVal vVoucherNumber As String, ByVal vSubCode As String, ByVal vMainRefCode As String, ByVal vRefType As String, ByVal vCostCode As String,
                        ByVal vItemSubCode As String, ByVal vSequence As String, ByVal vDescription As String, ByVal vCurrency As String,
                        ByVal vQuantity As Double, ByVal vUnitMs As String, ByVal vExchangeRate As Double, ByVal vUnitOriginal As Double,
                        ByVal vUnitBase As Double, ByVal vValueOriginal As Double, ByVal vValueBase As Double, ByVal vAppliedOriginal As Double,
                        ByVal vAppliedBase As Double, ByVal vGstRate As Double, ByVal vGSTBase As Double, ByVal vGSTOriginal As Double,
                        ByVal vLedgerCode As String, ByVal vSubLedgerCode As String, ByVal vLedgername As String, ByVal vComments As String,
                        ByVal vGst As String, ByVal vGroupID As String, ByVal vGroupName As String, ByVal pContactType As String,
                        ByVal pCustCode As String, ByVal pCustName As String, Optional ByVal pRefSqlCode As Decimal = 0, Optional ByVal pSourceRef As String = "", Optional ByVal pDueDays As Double = 0,
                        Optional ByVal pSalesDate As String = "")
        Try
            Dim strSql As String = ""
            vSequence = Global.z02Sales.m02Sales.m02Sales_GetNextSequence(vVoucherNumber)
            strSql = "INSERT INTO m02SalesDet(" _
                & "VoucherNumber, SubCode, MainRefCode, RefType, CostCode, ItemSubCode, Sequence, " _
                & "Description, Currency, Quantity, UnitMs, ExchangeRate, UnitOriginal, UnitBase, " _
                & "ValueOriginal, ValueBase, AppliedOriginal, AppliedBase, GstRate, GSTBase, GSTOriginal, LedgerCode, SubLedgerCode, " _
                & "Ledgername, Comments, Gst, TrCode, SubCat, GroupId, GrpDetName, DetailID, VONumber, TaxBase, " _
                & "ContactType, CustCode, CustName, " _
                & "StaffId, EntryDate, LastAddEditStaff, LastAddEdit, RefSqlCode, SourceRef, DueDate) "
            strSql = strSql & "VALUES(" _
                & "@VoucherNumber, @SubCode, @MainRefCode, @RefType, @CostCode, @ItemSubCode, @Sequence, " _
                & "@Description, @Currency, @Quantity, @UnitMs, @ExchangeRate, @UnitOriginal, @UnitBase, " _
                & "@ValueOriginal, @ValueBase, @AppliedOriginal, @AppliedBase, @GstRate, @GSTBase, @GSTOriginal, @LedgerCode, @SubLedgerCode, " _
                & "@Ledgername, @Comments, @Gst, @TrCode, @SubCat, @GroupId, @GrpDetName, @DetailID, @VONumber, @TaxBase, " _
                & "@ContactType, @CustCode, @CustName, " _
                & "@EntryStaff, GetDate(), @LastAddEditStaff, GetDate(), @RefSqlCode, @SourceRef, @DueDate) "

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
            cmdSql.Parameters.Add(New SqlParameter("@ItemSubCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@Sequence", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@Description", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@Currency", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@RefSqlCode", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@SourceRef", SqlDbType.NVarChar))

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
            cmdSql.Parameters.Add(New SqlParameter("@TrCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@SubCat", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@GroupId", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@GrpDetName", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@DetailID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@VONumber", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@TaxBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@ContactType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@CustCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@CustName", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@DueDate", SqlDbType.DateTime))

            cmdSql.Parameters.Add(New SqlParameter("@EntryStaff", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@LastAddEditStaff", SqlDbType.NVarChar))

            ' Set Parameter Values
            cmdSql.Parameters("@VoucherNumber").Value = vVoucherNumber
            cmdSql.Parameters("@SubCode").Value = vSubCode
            cmdSql.Parameters("@MainRefCode").Value = vMainRefCode
            cmdSql.Parameters("@RefType").Value = vRefType
            cmdSql.Parameters("@CostCode").Value = vCostCode
            cmdSql.Parameters("@ItemSubCode").Value = vItemSubCode
            cmdSql.Parameters("@Sequence").Value = vSequence
            cmdSql.Parameters("@Description").Value = vDescription
            cmdSql.Parameters("@Currency").Value = vCurrency
            cmdSql.Parameters("@RefSqlCode").Value = pRefSqlCode
            cmdSql.Parameters("@SourceRef").Value = pSourceRef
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
            cmdSql.Parameters("@TrCode").Value = ""
            cmdSql.Parameters("@SubCat").Value = ""
            cmdSql.Parameters("@GroupId").Value = vGroupID
            cmdSql.Parameters("@GrpDetName").Value = vGroupName
            cmdSql.Parameters("@DetailID").Value = ""
            cmdSql.Parameters("@VONumber").Value = ""
            cmdSql.Parameters("@TaxBase").Value = vValueBase
            cmdSql.Parameters("@ContactType").Value = pContactType
            cmdSql.Parameters("@CustCode").Value = pCustCode
            cmdSql.Parameters("@CustName").Value = pCustName
            cmdSql.Parameters("@Duedate").Value = DBNull.Value ' DateAdd("d", pDueDays, pSalesDate)

            cmdSql.Parameters("@EntryStaff").Value = UCase(vpStaffId)
            cmdSql.Parameters("@LastAddEditStaff").Value = UCase(vpStaffId)

            ' Execute Query
            cmdSql.ExecuteNonQuery()
            cls00Common.pProcessNullFields("m02SalesDet", vpConnStr, "VoucherNumber='" & vVoucherNumber & "'")
            ' Close Connection 
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        Catch ex As Exception
            MsgBox("<m05HPApplMast.pHPAppl_Sales_Detail_Insert> " & ex.Message)
        End Try
    End Sub
End Class
