Imports ZSelection
Imports System.Windows.Forms
Imports System.Data.SqlClient

Public Class z02Po
    'finish 
    Public Function m02PoMatrix_QtyNotEqual(ByVal pPoNumber As String) As Boolean
        m02PoMatrix_QtyNotEqual = False
        Try
            Dim vDsTemp As New DataSet

            vDsTemp = cls00Connection.getDataSet("SELECT * FROM m02PoMatrix WHERE " &
                    "PoNumber = '" & cls00Regional.String_Filter(pPoNumber) & "' AND " &
                    "QuantityOrder <> MatrixQty ", vpConnStr)

            If vDsTemp.Tables(0).Rows.Count <= 0 Then
                m02PoMatrix_QtyNotEqual = False
            Else
                m02PoMatrix_QtyNotEqual = True
            End If
            vDsTemp.Clear()
            vDsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z02Po.m02PoMatrix_QtyNotEqual> " & ex.Message)
        End Try
    End Function

    Public Sub Update_PURO(ByVal vDs02PO As DataSet, ByVal vDs02PoDist As DataSet, ByVal pAction As String)
        Try
            For i = 0 To vDs02PoDist.Tables(0).Rows.Count - 1
                Call Update_PURODet(vDs02PO, vDs02PoDist, pAction, i)
            Next i

        Catch ex As Exception
            MsgBox("<z02Po.Update_PURO> " & ex.Message)
        End Try
    End Sub

    Public Sub Update_PURODet(ByVal vDs02PO As DataSet, ByVal vDs02PoDist As DataSet, ByVal pAction As String, ByVal i As Integer)
        If pAction = "U" Then
            With vDs02PoDist
                Select Case cls00Regional.Nothing_toString(vDs02PoDist.Tables(0).Rows(i)!SubCode)
                    Case "PROJ"
                        Call cls12Project.ProjectTrans_Add(GetDsValue(vDs02PoDist, "RefType", i), GetDsValue(vDs02PoDist, "ItemCode", i), GetDsValue(vDs02PoDist, "CostCode", i),
                                GetDsValue(vDs02PO, "GlPeriod"), GetDsValue(vDs02PO, "CalendarPeriod"), "PURO",
                                GetDsValue(vDs02PO, "PODATE"), GetDsValue(vDs02PO, "PONumber"), GetDsValue(vDs02PoDist, "SubType", i),
                                GetDsValue(vDs02PO, "ContactType"), GetDsValue(vDs02PO, "CustCode"), GetDsValue(vDs02PoDist, "Description", i),
                                GetDsValue(vDs02PoDist, "UnitMs", i), Val(GetDsValue(vDs02PoDist, "QuantityOrder", i)), Val(GetDsValue(vDs02PoDist, "ValueOriginal", i)), , , "PURO", GetDsValue(vDs02PoDist, "code", i), Val(GetDsValue(vDs02PO, "ExchangeRate")))

                        If Trim$(cls00Regional.Nothing_toString(vDs02PoDist.Tables(0).Rows(i)!SubType)) = "SC" And Trim$(cls00Regional.Nothing_toString(vDs02PoDist.Tables(0).Rows(i)!SubContractID)) <> "" Then
                            Call cls12Project.m12SubContract_Recal_PoVal(cls00Regional.Nothing_toString(vDs02PoDist.Tables(0).Rows(i)!SubContractID))
                        End If
                    Case "STCK"
                        Call cls14Stock.m14Stock_PO(vDs02PO, vDs02PoDist, i, "U")
                        Call cls14Stock.m14Stock_UpdateLastPurchasePrice(GetDsValue(vDs02PoDist, "SubCode", i), GetDsValue(vDs02PoDist, "RefType", i), GetDsValue(vDs02PO, "ContactType"), GetDsValue(vDs02PO, "CustCode"), GetDsValue(vDs02PO, "CustName"), GetDsValue(vDs02PO, "PoNumber"), pAction)
                        'Update SODet if details is imported from SO
                        If Val(GetDsValue(vDs02PoDist, "RefSQLCode", i)) <> 0 Then
                            cls00Connection.UpdateData("update m02SODet set POSQLCode = " & GetDsValue(vDs02PoDist, "Code", i) & ",PONumber='" & GetDsValue(vDs02PO, "PoNumber") & "' where Code = " & Val(GetDsValue(vDs02PoDist, "RefSQLCode", i)))
                        End If
                    Case "STID"
                        If vppUpdatePurchasePriceIncludeSTID Then
                            Call cls14Stock.m14Stock_UpdateLastPurchasePrice(GetDsValue(vDs02PoDist, "SubCode", i), GetDsValue(vDs02PoDist, "RefType", i), GetDsValue(vDs02PO, "ContactType"), GetDsValue(vDs02PO, "CustCode"), GetDsValue(vDs02PO, "CustName"), GetDsValue(vDs02PO, "PoNumber"), pAction)
                        End If
                        Call cls14Stock.m14Stock_OnOrder_Recal(GetDsValue(vDs02PoDist, "RefType", i))

                    Case "DIST"
                        If DBNull2Str(GetDsValue(vDs02PoDist, "RefSQLCode", i)) <> "" AndAlso Format2Value(GetDsValue(vDs02PoDist, "RefSQLCode", i)) <> 0 Then
                            cls19WorkShop.WOAvgCostUpdate(GetDsValue(vDs02PoDist, "RefSQLCode", i), GetDsValue(vDs02PoDist, "SubCode", i))
                        End If

                    Case "WOST"
                        cls19WorkShop.WOAvgCostUpdate(GetDsValue(vDs02PoDist, "RefSQLCode", i), GetDsValue(vDs02PoDist, "SubCode", i))

                End Select
                If vpMod0732 And vppPoDocumentRevLog AndAlso Not m02Po_PoDetRevExists(Val(GetDsValue(vDs02PoDist, "Code", i))) Then
                    m02Po_InsertPoDetRevLog(GetDsValue(vDs02PoDist, "PoNumber", i), GetDsValue(vDs02PoDist, "SubCode", i), GetDsValue(vDs02PoDist, "RefType", i),
                            GetDsValue(vDs02PoDist, "CostCode", i), GetDsValue(vDs02PoDist, "ItemCode", i), GetDsValue(vDs02PoDist, "Description", i),
                            GetDsValue(vDs02PoDist, "Currency", i), Val(GetDsValue(vDs02PoDist, "QuantityOrder", i)), Val(GetDsValue(vDs02PoDist, "UnitOriginal", i)),
                            Val(GetDsValue(vDs02PoDist, "RefSQLCode", i)), GetDsValue(vDs02PoDist, "RefDocNo", i), "UPDATE ADD", Val(GetDsValue(vDs02PoDist, "Code", i)), GetDsValue(vDs02PoDist, "OrigRefType", i), 0)
                End If

            End With
        Else
            With vDs02PoDist
                Select Case cls00Regional.Nothing_toString(vDs02PoDist.Tables(0).Rows(i)!SubCode)
                    Case "PROJ"
                        Call cls12Project.ProjectTrans_Delete(GetDsValue(vDs02PoDist, "PONumber", i))

                        If Trim$(GetDsValue(vDs02PoDist, "SubType", i)) = "SC" And Trim$(GetDsValue(vDs02PoDist, "SubContractID", i)) <> "" Then
                            Call cls12Project.m12SubContract_Recal_PoVal(GetDsValue(vDs02PoDist, "SubContractID", i))
                        End If
                    Case "STCK"
                        Call cls14Stock.m14Stock_PO(vDs02PO, vDs02PoDist, i, "R")
                        Call cls14Stock.m14Stock_UpdateLastPurchasePrice(GetDsValue(vDs02PoDist, "SubCode", i), GetDsValue(vDs02PoDist, "RefType", i), GetDsValue(vDs02PO, "ContactType"), GetDsValue(vDs02PO, "CustCode"), GetDsValue(vDs02PO, "CustName"), GetDsValue(vDs02PO, "PoNumber"), pAction)
                    Case "STID"
                        If vppUpdatePurchasePriceIncludeSTID Then
                            Call cls14Stock.m14Stock_UpdateLastPurchasePrice(GetDsValue(vDs02PoDist, "SubCode", i), GetDsValue(vDs02PoDist, "RefType", i), GetDsValue(vDs02PO, "ContactType"), GetDsValue(vDs02PO, "CustCode"), GetDsValue(vDs02PO, "CustName"), GetDsValue(vDs02PO, "PoNumber"), pAction)
                        End If
                End Select
            End With

        End If
    End Sub

    'finish
    Public Sub pUpdatePrdet(ByVal prno As String, ByVal prsql As String) '[chengwenkai]st1103-76 1239 14032011
        If prno = "" Or prsql = "" Then Exit Sub
        Try
            Dim Ds As New DataSet
            Ds = cls00Connection.getDataSet("select sum(a.quantityOrder) as qty from m02podet a,m02po b where a.ponumber=b.ponumber  and a.PRSql='" & prsql & "' and b.poststatus='P'")
            If RowCount(Ds) > 0 Then
                cls00Connection.UpdateData("update m02PurchaseRequisitiondet set PoQty=" & Val(GetDsValue(Ds, "Qty")) & " where code=" & prsql & "")
            Else
                cls00Connection.UpdateData("update m02PurchaseRequisitiondet set PoQty=0 where code=" & prsql & "")
            End If
            Ds.Clear()
            Ds.Dispose()
        Catch ex As Exception
            MsgBox("<z02Po.pUpdatePrdet> " & ex.Message)
        End Try
    End Sub
    'finish
    Sub PO_Detail_Insert2(ByVal vPoNumber As String, ByVal vSubCode As String, ByVal vMainRefCode As String, ByVal vRefType As String, ByVal vCostCode As String,
                            ByVal vItemCode As String, ByVal vDetailCode As String, ByVal vSequence As String, ByVal vDescription As String, ByVal vCurrency As String,
                            ByVal vQuantity As Double, ByVal vUnitMs As String, ByVal vExchangeRate As Double, ByVal vQuantityOrder As Double,
                            ByVal vQuantityIn As Double, ByVal vQuantityBill As Double, ByVal vUnitOriginal As Double, ByVal vValueOriginal As Double, ByVal vAppliedBill As Double,
                            ByVal vLedgerCode As String, ByVal vSubLedgerCode As String, ByVal vLedgername As String, ByVal vComments As String, ByVal vGst As String,
                            ByVal vBillStatus As String, ByVal vDeliveryStatus As String, ByVal vSource As String, ByVal vDiscP As Double, ByVal vSubType As String)
        Try
            Dim insertStr As String
            insertStr = "insert into m02POdet(PONumber,SubCode,Sequence,MainRefCode,RefType,BillStatus,DeliverStatus,CostCode,ItemCode," &
                                      "DetailCode,Description,Currency,QuantityOrder,QuantityIN,QuantityBill,UnitMs,UnitOriginal,ValueOriginal,AppliedBill," &
                                      "LEDGERCODE,Ledgername,Comments,Source,DiscP,SubType) values('" &
                                      vPoNumber & "','" & vSubCode & "','" & vSequence & "','" & vMainRefCode & "','" & vRefType & "','" & vBillStatus & "','" & vDeliveryStatus & "','" & vCostCode & "','" & vItemCode & "','" &
                                      vDetailCode & "','" & vDescription & "','" & vCurrency & "'," & vQuantityOrder & "," & vQuantityIn & "," & vQuantityBill & ",'" & vUnitMs & "'," & vUnitOriginal & "," & vValueOriginal & "," &
                                      vAppliedBill & ",'" & vLedgerCode & "','" & vLedgername & "','" & vComments & "','" & vSource & "'," & vDiscP & ",'" & vSubType & "')"
            If cls00Connection.UpdateData(insertStr, vpConnStr) = False Then MsgBox("insert m02POdet error!")
        Catch ex As Exception
            MsgBox("<z02Po.PO_Detail_Insert2> " & ex.Message)
        End Try
    End Sub
    'finish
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
            MsgBox("<z00Common.InitSqlCode> " & ex.Message)
        End Try
    End Function

    Public Sub m02Po_QuantityBill(ByVal pPoNumber As String, ByVal pRefType As String, ByVal pQuantity As Double,
    Optional ByVal pSubCode As String = "", Optional ByVal pCode As Double = 0, Optional ByVal pSequence As String = "")
        Try
            'Quantity Bill
            If pCode = 0 Then   ' By Po Number, RefType, SubCode
                cls00Connection.UpdateData("Update m02POdet set QuantityBill = 0 WHERE " &
                    "PoNumber = '" & cls00Regional.String_Filter(pPoNumber) & "' AND " &
                    "RefType = '" & cls00Regional.String_Filter(pRefType) & "' AND QuantityBill IS NULL " & IIf(pSequence = "", "", " and Sequence='" & cls00Regional.String_Filter(pSequence) & "'"))

                cls00Connection.UpdateData("Update m02POdet set WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', QuantityBill = QuantityBill + " & pQuantity & ", QuantityIn = QuantityIn + " & pQuantity & " WHERE " &
                    "PoNumber = '" & cls00Regional.String_Filter(pPoNumber) & "' AND " &
                    "RefType = '" & cls00Regional.String_Filter(pRefType) & "' AND " &
                    "SubCode Like '" & pSubCode & "%'" & IIf(pSequence = "", "", " and Sequence='" & cls00Regional.String_Filter(pSequence) & "'"))
            Else                ' By Po Number, Code
                Dim strQty As String = "CASE WHEN SubCode='STCK' THEN IsNull((SELECT SUM(A.Quantity) FROM m02PayableDet A INNER JOIN m02Payable B On A.VoucherNumber=B.VoucherNumber WHERE A.PoCode=m02PoDet.Code And B.PostStatus='P'), 0) " &
                                            "+ IsNull((SELECT SUM(A.oQtyIn) FROM m14GRNdet A INNER JOIN m14GRN B On A.GrNote=B.GrNote WHERE A.PoCode=m02PoDet.Code And B.Status='P'), 0) " &
                                            "Else IsNull((SELECT SUM(A.Quantity) FROM m02PayableDet A INNER JOIN m02Payable B On A.VoucherNumber=B.VoucherNumber WHERE A.PoCode=m02PoDet.Code And B.PostStatus='P'), 0) " &
                                            "END"
                cls00Connection.UpdateData("Update m02POdet set QuantityBill = 0, QuantityIn = 0 WHERE " &
                    "PoNumber = '" & cls00Regional.String_Filter(pPoNumber) & "' AND " &
                    "Code = " & pCode & " AND QuantityBill IS NULL" & IIf(pSequence = "", "", " and Sequence='" & cls00Regional.String_Filter(pSequence) & "'"))

                cls00Connection.UpdateData("Update m02POdet set WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', QuantityBill = " & strQty & ", QuantityIn = " & strQty & " WHERE " &
                    "PoNumber = '" & cls00Regional.String_Filter(pPoNumber) & "' AND " &
                    "Code = " & pCode & " " & IIf(pSequence = "", "", " and Sequence='" & cls00Regional.String_Filter(pSequence) & "'"))

                cls00Connection.UpdateData("Update m02POdet set QuantityBill = 0 WHERE " &
                    "PoNumber = '" & cls00Regional.String_Filter(pPoNumber) & "' AND " &
                    "Code = " & pCode & " AND SubCode='STID'")
            End If

            'Bill Status
            '    If pQuantity > 0 Then
            '[/chengwenkai]ST0910-76 1404 271009
            cls00Connection.UpdateData("Update m02POdet set WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', QuantityBill = 0 WHERE " &
                    "PoNumber = '" & cls00Regional.String_Filter(pPoNumber) & "' AND " &
                    " QuantityBill is null ")
            '[chengwenkai/]ST0910-76 1404 271009


            cls00Connection.UpdateData("Update m02PO set WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', BillStatus = 'Y' WHERE " &
                "PoNumber = '" & cls00Regional.String_Filter(pPoNumber) & "' AND " &
                "PoNumber NOT IN " &
                "(SELECT PoNumber from m02POdet WHERE PoNumber = '" & cls00Regional.String_Filter(pPoNumber) & "' AND " &
                " QuantityOrder <> QuantityBill)")
            '    Else
            cls00Connection.UpdateData("Update m02PO set WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', BillStatus = 'O' WHERE " &
                "PoNumber = '" & cls00Regional.String_Filter(pPoNumber) & "' AND " &
                "PoNumber IN " &
                "(SELECT PoNumber from m02POdet WHERE PoNumber = '" & cls00Regional.String_Filter(pPoNumber) & "' AND " &
                " QuantityOrder <> QuantityBill)")
            '    End If

            'Bill Original, Balance Original
            cls00Connection.UpdateData("Update m02PO SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', BillOriginal = (SELECT SUM(m02PayableDet.ValueOriginal) FROM m02Payable,m02PayableDet " &
            "WHERE m02Payable.VoucherNumber=m02PayableDet.VoucherNumber AND m02PayableDet.PoNumber = '" & cls00Regional.String_Filter(pPoNumber) & "' " &
            "AND m02Payable.PostStatus='P') WHERE PoNumber = '" & cls00Regional.String_Filter(pPoNumber) & "' ")

            cls00Connection.UpdateData("Update m02PO SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', BillOriginal = 0 WHERE BillOriginal IS NULL AND PoNumber = '" & cls00Regional.String_Filter(pPoNumber) & "' ")

            cls00Connection.UpdateData("Update m02PO SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', BalanceOriginal=ValueOriginal-BillOriginal WHERE PoNumber = '" & cls00Regional.String_Filter(pPoNumber) & "' ")



        Catch ex As Exception
            MsgBox("<z00Common.m02Po_QuantityBill> " & ex.Message)
        End Try
    End Sub

    Public Sub Print_PO(ByVal pPONumber As String)
        Try
            Dim vDs02PO As New DataSet, vStatus As String, strReport As String
            vDs02PO = cls00Connection.getDataSet("SELECT * FROM m02PO WHERE PoNumber = '" & cls00Regional.String_Filter(pPONumber) & "' ")
            If RowCount(vDs02PO) <= 0 Then Exit Sub
            strReport = "\02PUR00.RPT"

            Call cls00Common.Report_Init(vpReportDocument, strReport)

            vStatus = ""

            If GetDsValue(vDs02PO, "PostStatus") = "V" Then
                vStatus = "V O I D !"
            End If

            vpReportDocument.SetParameterValue("pStatus", vStatus)
            vpReportDocument.SetParameterValue("pPoNumber", pPONumber)
            vpReportDocument.SetParameterValue("pCompanyRoc", vppCompanyRoc)
            vpReportDocument.SetParameterValue("pGstRegNos", vppGstRegNos)

            vDs02PO.Clear() : vDs02PO.Dispose()
            Dim Printing As New F00REPORT
            Printing.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source
            Printing.ShowDialog() ' Print report in Crystal Report Viewer
            vpReportDocument.Close()
        Catch ex As Exception
            MsgBox("<z02PO.Print_PO> " & ex.Message)
        End Try
    End Sub

    Public Sub pRecalulate(ByVal PoNumber As String)
        Try
            If PoNumber = "" Then Exit Sub
            Dim vNumberItem As Integer
            Dim vTotalQuantity As Double
            Dim oDistValueOriginal As Double
            oDistValueOriginal = 0
            vNumberItem = 0
            vTotalQuantity = 0
            Using vDs02PoDist = cls00Connection.getDataSet("SELECT * FROM m02PoDet WHERE PoNumber = '" & PoNumber & "' ORDER BY Sequence,Code ", vpConnStr)
                If vDs02PoDist.Tables(0).Rows.Count > 0 Then
                    For i = 0 To vDs02PoDist.Tables(0).Rows.Count - 1
                        vNumberItem = vNumberItem + 1
                        vTotalQuantity = vTotalQuantity + Val(cls00Regional.Nothing_toString(vDs02PoDist.Tables(0).Rows(i)!QuantityOrder))
                        oDistValueOriginal = oDistValueOriginal + Val(cls00Regional.Nothing_toString(vDs02PoDist.Tables(0).Rows(i)!ValueOriginal))
                    Next i
                End If
            End Using

            If cls00Common.pGetFiledValueBool("m02po", "IncGST", "PoNumber", PoNumber, vpConnStr) Then
                Dim gstpercent As Decimal = cls00GST.Gst_Rate(cls00Common.pGetFiledValue("m02po", "GST", "PoNumber", PoNumber, vpConnStr))
                oDistValueOriginal = oDistValueOriginal * (100 / (100 + gstpercent))
            End If

            Dim sqlString As String =
                " update m02po set WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" &
                 cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', " &
                " EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) &
                "', NumberItem=" & vNumberItem & ",TotalQuantity=" & vTotalQuantity & ",ValueOriginal=" & oDistValueOriginal & ",BalanceOriginal=" &
                oDistValueOriginal & "-BillOriginal  where PoNumber='" & PoNumber & "'"


            If cls00Connection.UpdateData(sqlString, vpConnStr) = False Then MsgBox("update  error!")

        Catch ex As Exception
            MsgBox("<f02PoEdit.pRecalulate> " & ex.Message)
        End Try
    End Sub
    'finish
    Public Sub m02Po_QuantityIn_Recal(ByVal pPoNumber As String, ByVal pRefType As String, Optional ByVal pCode As Double = 0)
        Try
            cls00Connection.UpdateData("Update m02POdet set WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', QuantityIn = " &
                "(SELECT SUM(B.oQtyIn) FROM m14GRN A, m14GRNdet B WHERE A.GrNote=B.GrNote AND A.Status='P' AND " &
                " B.StockID='" & cls00Regional.String_Filter(pRefType) & "' " & IIf(pCode = 0, "", "AND m02POdet.CODE='" & pCode & "'") & " AND B.PoNo=m02POdet.PoNumber AND B.PoCode=m02POdet.code " &
                IIf(pCode = 0, "", " AND B.PoCode=m02POdet.Code ") & ") " &
                "WHERE PoNumber = '" & cls00Regional.String_Filter(pPoNumber) & "' AND " &
                "RefType = '" & cls00Regional.String_Filter(pRefType) & "' " &
                IIf(pCode = 0, "", " AND Code = " & pCode))

            cls00Connection.UpdateData("Update m02POdet set WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', QuantityIn = 0 WHERE " &
                "PoNumber = '" & cls00Regional.String_Filter(pPoNumber) & "' AND " &
                "RefType = '" & cls00Regional.String_Filter(pRefType) & "' AND QuantityIn IS NULL")

        Catch ex As Exception
            MsgBox("<f02PoEdit.m02Po_QuantityIn_Recal> " & ex.Message)
        End Try
    End Sub
    'finish
    Public Sub m02PoMatrix_QuantityIn_Recal(ByVal pPoNumber As String, ByVal pMatrixCode As Double)
        Try
            If pMatrixCode = 0 Then Exit Sub

            'Quantity IN
            cls00Connection.UpdateData("Update m02POmatrix set QuantityIn = " &
                "(SELECT SUM(B.QtyIn) FROM m14GRN A, m14GRNmatrix B WHERE A.GrNote=B.GrNote AND A.Status='P' AND " &
                " B.MatrixCode=" & pMatrixCode & " AND B.PoNo=m02POmatrix.PoNumber) " &
                "WHERE PoNumber = '" & cls00Regional.String_Filter(pPoNumber) & "' AND " &
                "MatrixCode = " & pMatrixCode & " ")

            cls00Connection.UpdateData("Update m02POmatrix set QuantityIn = 0 WHERE " &
                "PoNumber = '" & cls00Regional.String_Filter(pPoNumber) & "' AND " &
                "MatrixCode = " & pMatrixCode & " AND QuantityIn IS NULL")
        Catch ex As Exception
            MsgBox("<f02PoEdit.m02PoMatrix_QuantityIn_Recal> " & ex.Message)
        End Try
    End Sub
    'finish
    Public Function m02PO_CalMfcRgPrc(ByVal pStockID As String) As Double
        Try
            Dim LSsql As String, LNUnitPrice As Double
            Dim LRs14Stock As New DataSet

            LSsql = "SELECT MFC_Cost, RetailGroup, RGDiscount FROM m14Stock WHERE StockID = '" & pStockID & "' "
            LRs14Stock = cls00Connection.getDataSet(LSsql)

            LNUnitPrice = 0
            With LRs14Stock
                If RowCount(LRs14Stock) > 0 Then
                    If Val(GetDsValue(LRs14Stock, "MFC_Cost")) <> 0 And GetDsValue(LRs14Stock, "RetailGroup") <> "" And Val(GetDsValue(LRs14Stock, "RGDiscount")) <> 0 Then
                        LNUnitPrice = Math.Round(Val(GetDsValue(LRs14Stock, "MFC_Cost")) - (Val(GetDsValue(LRs14Stock, "MFC_Cost")) * (Val(GetDsValue(LRs14Stock, "RGDiscount")) / 100)) + 0.005, 2)
                    End If
                End If
            End With
            m02PO_CalMfcRgPrc = LNUnitPrice
            LRs14Stock.Clear()
            LRs14Stock.Dispose()
        Catch ex As Exception
            m02PO_CalMfcRgPrc = 0
            MsgBox("<f02PoEdit.m02PoMatrix_QuantityIn_Recal> " & ex.Message)
        End Try
    End Function

    Public Function StockID_Exist(ByVal vPoNumber As String, ByVal vRefType As String, ByVal subcode As String) As Boolean
        StockID_Exist = False
        Try
            Dim dsTemp As New DataSet

            dsTemp = cls00Connection.getDataSet("SELECT * FROM m02PODet WHERE PoNumber = '" &
                cls00Regional.String_Filter(Trim(vPoNumber)) & "' AND RefType = '" & cls00Regional.String_Filter(Trim(vRefType)) &
                "' AND SubCode='" & cls00Regional.String_Filter(Trim(subcode)) & "'")

            If RowCount(dsTemp) = 0 Then
                StockID_Exist = False
            Else
                StockID_Exist = True
            End If
        Catch ex As Exception
            MsgBox("<z02PO.StockID_Exist>" & ex.Message)
        End Try
    End Function
    'finish
    Public Sub m02PO_Process_AsPerDate(ByVal pAsPerDate As String)
        Try
            If cls00Regional.Date_Valid(pAsPerDate) = False Then Exit Sub
            Dim DicPara As New Dictionary(Of String, Object)
            DicPara.Add("DateTime#@CutOffDate", CDate(pAsPerDate))
            cls00SPF.ExecuteProc("sp02_PO_Process_CutOffDate", DicPara)
            DicPara.Clear() : DicPara = Nothing
        Catch ex As Exception
            MsgBox("<z02PO.m02PO_Process_AsPerDate>" & ex.Message)
        End Try
    End Sub

    Public Sub m02PO_Process_AsPerDate_IncludeUnpostGRNIncoming(ByVal pAsPerDate As String)
        Try
            If cls00Regional.Date_Valid(pAsPerDate) = False Then Exit Sub
            Dim strSql As String = "UPDATE m02PoDet SET CutOffQtyIn = 0, CufOffGRNOValue = 0, CutOffGRNValue = 0, CutOffQtyBilled = 0, CufOffBilledOValue = 0, CutOffBilledValue = 0"
            cls00Connection.UpdateData(strSql)

            strSql = "UPDATE m02PoDet SET CutOffQtyIn = CutOffQtyIn + IsNull(B.QtyIn, 0), CufOffGRNOValue = CufOffGRNOValue + IsNull(B.GRN_OValue, 0), CutOffGRNValue = CutOffGRNValue + IsNull(B.GRN_Value, 0) " &
                         "FROM m02PoDet A INNER JOIN " &
                         "(SELECT SUM(C.QtyIn) AS QtyIn, SUM(C.OValue) AS GRN_OValue, SUM(C.Value) AS GRN_Value, A.Code FROM m02PoDet A " &
                             "LEFT OUTER JOIN m02Po B ON A.PoNumber = B.PoNumber " &
                             "LEFT OUTER JOIN m14GRNDet C ON A.RefType = C.StockID AND A.Code = C.PoCode " &
                             "LEFT OUTER JOIN m14GRN D ON C.GrNote = D.GrNote AND D.GrDate <= CONVERT(DATE,'" & pAsPerDate & "',103) AND (D.Status = 'P' Or D.Status = 'O') " &
                         "WHERE B.PostStatus = 'P' And A.SubCode='STCK' " &
                         "GROUP BY A.Code) As B " &
                         "ON A.Code = B.Code And A.SubCode='STCK' " &
                     "WHERE A.SubCode='STCK' "
            cls00Connection.UpdateData(strSql)

            strSql = "UPDATE m02PoDet SET CutOffQtyIn = CutOffQtyIn + IsNull(B.QtyIn, 0), CufOffGRNOValue = CufOffGRNOValue + IsNull(B.GRN_OValue, 0), CutOffGRNValue = CutOffGRNValue + IsNull(B.GRN_Value, 0) " &
                         "FROM m02PoDet A INNER JOIN " &
                         "(SELECT SUM(C.Qty) AS QtyIn, SUM(C.OValue) AS GRN_OValue, SUM(C.OValue * IsNull(C.ExchangeRate, 1)) AS GRN_Value, A.Code FROM m02PoDet A " &
                             "LEFT OUTER JOIN m02Po B ON A.PoNumber = B.PoNumber " &
                             "LEFT OUTER JOIN m14StockIncomingDet C ON A.RefType = C.StockID AND A.Code = C.PoSQLCode " &
                             "LEFT OUTER JOIN m14StockIncoming D ON C.DocRef = D.DocRef AND D.DocDate <= CONVERT(DATE,'" & pAsPerDate & "',103) AND (D.GRNStatus = 'P' Or D.GRNStatus = 'O') " &
                         "WHERE B.PostStatus = 'P' And A.SubCode='STID' " &
                         "GROUP BY A.Code) As B " &
                         "ON A.Code = B.Code And A.SubCode='STID' " &
                     "WHERE A.SubCode='STID' "
            cls00Connection.UpdateData(strSql)

            strSql = "UPDATE m02PoDet SET CutOffQtyBilled = D.QtyBilled, CufOffBilledOValue = D.AP_OValue, CutOffBilledValue = D.AP_Value " &
                         "FROM m02PoDet C INNER JOIN " &
                         "(SELECT SUM(ISNULL(C.ValueBase, 0)) AS AP_Value, SUM(ISNULL(C.ValueOriginal, 0)) AS AP_OValue, SUM(ISNULL(C.Quantity, 0) + ISNULL(E.Qty, 0)) AS QtyBilled, A.Code FROM m02PoDet A " &
                             "LEFT OUTER JOIN m02Po B ON A.PoNumber = B.PoNumber " &
                             "LEFT OUTER JOIN m02PayableDet C ON A.RefType = C.RefType AND A.Code = C.PoCode " &
                             "LEFT OUTER JOIN m02Payable D ON C.VoucherNumber = D.VoucherNumber AND D.SalesDate <= CONVERT(DATE,'" & pAsPerDate & "',103) AND (D.PostStatus = 'P' Or D.PostStatus = 'O') " &
                             "LEFT OUTER JOIN m14StockIncomingDet E ON A.Code = E.PoSQLCode " &
                             "LEFT OUTER JOIN m14StockIncoming F ON E.DocRef = F.DocRef " &
                         "WHERE B.PostStatus = 'P' " &
                         "GROUP BY A.Code) As D " &
                         "ON C.Code = D.Code "
            cls00Connection.UpdateData(strSql)

        Catch ex As Exception
            MsgBox("<z02PO.m02PO_Process_AsPerDate_IncludeUnpostGRNIncoming>" & ex.Message)
        End Try
    End Sub

    Public Function GetPorintCounter(ByVal pVoucherNumber As String) As String
        Dim LSsql As String, LRs02Sales As New DataSet
        LSsql = "SELECT PrintCounter FROM m02Po WHERE PoNumber = '" & pVoucherNumber & "' "
        LRs02Sales = cls00Connection.getDataSet(LSsql)
        If RowCount(LRs02Sales) > 0 Then
            GetPorintCounter = GetDsValue(LRs02Sales, "PrintCounter")
        Else
            GetPorintCounter = 0
        End If
        LRs02Sales.Clear()
        LRs02Sales.Dispose()
    End Function

    Public Function DocControlByCompany(ByVal pPrefix As String, ByVal pLength As Integer, ByVal pCalPeriod As String, ByVal pRunNumber As Decimal, ByVal pCode As Decimal) As String
        DocControlByCompany = "" ' Initialize the Return value
        pRunNumber = pRunNumber + 1

        Dim strZeros As String, strPrefix As String, strFormatMethod As String, strSeparator As String
        Dim setWidth As Integer

        strPrefix = pPrefix
        strFormatMethod = cls07Parameter.Parameter_Retrieve("DOC-FORMAT-METHOD")
        strSeparator = "-"
        pPrefix = pPrefix & pCalPeriod
        Try
            strZeros = ""

            Dim i As Integer

            If pLength = 0 Then                     ' Use 6 and save it in Doc Control
                strZeros = "000000"
                setWidth = 6
            Else                                        ' Use vLength and save it in Doc Control
                For i = 1 To pLength
                    strZeros = strZeros & "0"
                Next i
                setWidth = pLength
            End If

            Select Case strFormatMethod
                Case "YYYY", "YYMM", "MMYY"
                    Dim strFormat As String = ""
                    strFormat = Format(CDate("01/" & Right(pCalPeriod, 2) & "/" & Left(pCalPeriod, 4)), Replace(strFormatMethod, "Y", "y"))
                    strPrefix = strPrefix & strFormat
                    ' Set prefix without period
                Case "NONE"
                    strPrefix = strPrefix
                Case Else
                    ' Prefix + Period
                    strPrefix = strPrefix & pCalPeriod
            End Select

            ' Prefix + Period + the number of digits
            strPrefix = strPrefix & strSeparator & Format(Val(pRunNumber), strZeros)

            Dim strSqlUpdate As String = "UPDATE m03Company SET PONumber=" & pRunNumber & " where code = " & pCode

            If cls00Connection.UpdateData(strSqlUpdate) = False Then
                MsgBox("Fail Updating Document Control. Please Check Connection")
            End If
            DocControlByCompany = strPrefix ' Return the Doc Prefix to the calling function
        Catch ex As Exception
            MsgBox("<z02Po.DocControlByCompany> " & ex.Message)
        End Try
    End Function

    Public Sub RecalculatePOHeader(ByVal poNumber As String)

        Using dsTmp As DataSet = cls00Connection.getDataSet("
            SELECT COUNT(1) AS NumberItem, SUM(QuantityOrder) AS TotalQuantity, SUM(ValueOriginal) AS ValueOriginal
            FROM m02PODet
            WHERE PONumber='" & cls00Regional.String_Filter(poNumber) & "'")


            cls00Connection.UpdateData("
                UPDATE m02PO SET 
                    NumberItem=" & Val(GetDsValue(dsTmp, "NumberItem")) & ", TotalQuantity=" & Val(GetDsValue(dsTmp, "TotalQuantity")) & ",
                    ValueOriginal=" & Val(GetDsValue(dsTmp, "ValueOriginal")) & ", BalanceOriginal=" & Val(GetDsValue(dsTmp, "ValueOriginal")) & "-BillOriginal
                WHERE PONumber='" & cls00Regional.String_Filter(poNumber) & "'")

        End Using

    End Sub


#Region "DOCUMENT REVISION LOG"

    Public Sub m02Po_InsertPoDetRevLog(ByVal pPoNumber As String, ByVal pSubCode As String, ByVal pRefType As String, ByVal pCostCode As String,
                                       ByVal pItemCode As String, ByVal pDescription As String, ByVal pCurrency As String, ByVal pQuantityOrder As Decimal,
                                       ByVal pUnitOriginal As Decimal, ByVal pSoSqlCode As Decimal, ByVal pSoNumber As String, ByVal pAction As String,
                                       ByVal pRefSqlCode As Decimal, ByVal pOrigRefType As String, ByVal pReplaceQuantity As Integer)
        Dim Revision As Integer = m02Po_GetPoCurrentRev(pPoNumber)
        Dim SubRevision As Integer = m02Po_GetPoMaxSubRevision(pPoNumber) + 1

        Dim initSqlCode As Integer = cls00Common.InitSqlCode("M02PODET_REV", "PoNumber", "SubRevStaff", vpStaffId, vpConnStr)
        If DBSetNull2Zero("M02PODET_REV", "Code", initSqlCode) = False Then MsgBox("SET NUMBERIC ERROR !")

        Dim conn As New SqlConnection(vpConnStr)

        Try
            Dim strSql As String = " UPDATE M02PODET_REV SET " &
                                    " PoNumber =@PoNumber, " &
                                    " SubCode =@SubCode, " &
                                    " RefType =@RefType, " &
                                    " CostCode =@CostCode, " &
                                    " ItemCode =@ItemCode, " &
                                    " Description =@Description, " &
                                    " Currency =@Currency, " &
                                    " QuantityOrder =@QuantityOrder, " &
                                    " UnitOriginal =@UnitOriginal, " &
                                    " SOSQLCode =@SOSQLCode, " &
                                    " SONumber =@SONumber, " &
                                    " Action =@Action, " &
                                    " RefSqlCode =@RefSqlCode, " &
                                    " Revision =@Revision, " &
                                    " SubRevision =@SubRevision, " &
                                    " SubRevDate =GetDate(), " &
                                    " SubRevStaff =@SubRevStaff, " &
                                      " OrigRefType =@OrigRefType " &
                                    " WHERE Code =@Code "

            ' Establish Connection
            conn.Open()

            Dim dsFieldLength As New DataSet
            dsFieldLength = pGetTableFields("M02PODET_REV", vpConnStr)


            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            ' Add Parameters
            cmdSql.Parameters.Add(New SqlParameter("@PoNumber", SqlDbType.NVarChar)).Value = Strings.Left(pPoNumber, pGetFieldLength(dsFieldLength, "Description"))
            cmdSql.Parameters.Add(New SqlParameter("@SubCode", SqlDbType.NVarChar)).Value = Strings.Left(pSubCode, pGetFieldLength(dsFieldLength, "SubCode"))
            cmdSql.Parameters.Add(New SqlParameter("@RefType", SqlDbType.NVarChar)).Value = Strings.Left(pRefType, pGetFieldLength(dsFieldLength, "RefType"))
            cmdSql.Parameters.Add(New SqlParameter("@CostCode", SqlDbType.NVarChar)).Value = Strings.Left(pCostCode, pGetFieldLength(dsFieldLength, "CostCode"))
            cmdSql.Parameters.Add(New SqlParameter("@ItemCode", SqlDbType.NVarChar)).Value = Strings.Left(pItemCode, pGetFieldLength(dsFieldLength, "ItemCode"))
            cmdSql.Parameters.Add(New SqlParameter("@Description", SqlDbType.NVarChar)).Value = Strings.Left(pDescription, pGetFieldLength(dsFieldLength, "Description"))
            cmdSql.Parameters.Add(New SqlParameter("@Currency", SqlDbType.NVarChar)).Value = Strings.Left(pCurrency, pGetFieldLength(dsFieldLength, "Currency"))
            If pAction = "REPLACEADD" Then
                pQuantityOrder = pReplaceQuantity
            End If
            cmdSql.Parameters.Add(New SqlParameter("@QuantityOrder", SqlDbType.NVarChar)).Value = pQuantityOrder
            cmdSql.Parameters.Add(New SqlParameter("@UnitOriginal", SqlDbType.NVarChar)).Value = pUnitOriginal
            cmdSql.Parameters.Add(New SqlParameter("@SOSQLCode", SqlDbType.NVarChar)).Value = pSoSqlCode
            cmdSql.Parameters.Add(New SqlParameter("@SONumber", SqlDbType.NVarChar)).Value = Strings.Left(pSoNumber, pGetFieldLength(dsFieldLength, "SONumber"))
            cmdSql.Parameters.Add(New SqlParameter("@Action", SqlDbType.NVarChar)).Value = Strings.Left(pAction, pGetFieldLength(dsFieldLength, "Action"))
            cmdSql.Parameters.Add(New SqlParameter("@RefSqlCode", SqlDbType.Decimal)).Value = pRefSqlCode
            cmdSql.Parameters.Add(New SqlParameter("@Revision", SqlDbType.Decimal)).Value = Revision
            cmdSql.Parameters.Add(New SqlParameter("@SubRevision", SqlDbType.Decimal)).Value = SubRevision
            cmdSql.Parameters.Add(New SqlParameter("@SubRevStaff", SqlDbType.NVarChar)).Value = Strings.Left(vpStaffId, pGetFieldLength(dsFieldLength, "Description"))
            cmdSql.Parameters.Add(New SqlParameter("@OrigRefType", SqlDbType.NVarChar)).Value = Strings.Left(pOrigRefType, pGetFieldLength(dsFieldLength, "OrigRefType"))
            cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal)).Value = initSqlCode

            ' Execute Query
            cmdSql.ExecuteNonQuery()
            Call cls00Common.pProcessNullFields("M02PODET_REV", vpConnStr, "code=" & initSqlCode)
        Catch ex As Exception
            MsgBox("<z02PO.m02Po_InsertPoDetRevLog> " & ex.Message)
        Finally
            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        End Try
    End Sub

    Public Function m02Po_GetPoMaxSubRevision(ByVal pPoNumber As String) As Integer
        m02Po_GetPoMaxSubRevision = 0
        Try
            Dim dsPoRev As DataSet = cls00Connection.getDataSet("SELECT Max(SubRevision) As MaxSubRevision FROM M02PODET_REV WHERE PoNumber='" & cls00Regional.String_Filter(pPoNumber) & "'")
            If RowCount(dsPoRev) > 0 Then
                m02Po_GetPoMaxSubRevision = Val(GetDsValue(dsPoRev, "MaxSubRevision"))
            End If
            dsPoRev.Clear()
            dsPoRev.Dispose()
        Catch ex As Exception
            MsgBox("<z02PO.m02Po_GetPoMaxSubRevision>" & ex.Message)
        End Try
    End Function

    Public Function m02Po_PoDetRevExists(ByVal pRefSqlCode As Integer) As Boolean
        m02Po_PoDetRevExists = False
        Try
            Dim dsPoRev As DataSet = cls00Connection.getDataSet("SELECT * FROM M02PODET_REV WHERE RefSqlCode=" & pRefSqlCode)
            If RowCount(dsPoRev) > 0 Then
                m02Po_PoDetRevExists = True
            End If
            dsPoRev.Clear()
            dsPoRev.Dispose()
        Catch ex As Exception
            MsgBox("<z02PO.m02Po_PoDetRevExists>" & ex.Message)
        End Try
    End Function

    Public Function m02Po_GetPoCurrentRev(ByVal pPoNumber As String) As Integer
        m02Po_GetPoCurrentRev = 0
        Try
            Dim dsPoRev As DataSet = cls00Connection.getDataSet("SELECT Max(Revision) As MaxRevision FROM M02PO_REV WHERE PoNumber='" & cls00Regional.String_Filter(pPoNumber) & "'")
            If RowCount(dsPoRev) > 0 AndAlso Val(GetDsValue(dsPoRev, "MaxRevision")) > 0 Then
                m02Po_GetPoCurrentRev = Val(GetDsValue(dsPoRev, "MaxRevision"))
            Else
                m02Po_GenPoNextRev(pPoNumber)
                m02Po_GetPoCurrentRev = 1
            End If
            dsPoRev.Clear()
            dsPoRev.Dispose()
        Catch ex As Exception
            MsgBox("<z02PO.m02Po_GetPoCurrentRev>" & ex.Message)
        End Try
    End Function

    Public Sub m02Po_GenPoNextRev(ByVal pPoNumber As String)
        Try
            Dim dsPoRev As DataSet = cls00Connection.getDataSet("SELECT Max(Revision) As MaxRevision FROM M02PO_REV WHERE PoNumber='" & cls00Regional.String_Filter(pPoNumber) & "'")
            If RowCount(dsPoRev) > 0 Then
                cls00Connection.UpdateData("INSERT INTO M02PO_REV(PoNumber, Revision, RevDate, RevStaff) Values('" & cls00Regional.String_Filter(pPoNumber) & "', " & (Val(GetDsValue(dsPoRev, "MaxRevision")) + 1) & ", GetDate(), '" & cls00Regional.String_Filter(vpStaffId) & "')")
            Else
                cls00Connection.UpdateData("INSERT INTO M02PO_REV(PoNumber, Revision, RevDate, RevStaff) Values('" & cls00Regional.String_Filter(pPoNumber) & "', 1, GetDate(), '" & cls00Regional.String_Filter(vpStaffId) & "')")
            End If
            dsPoRev.Clear()
            dsPoRev.Dispose()
        Catch ex As Exception
            MsgBox("<z02PO.m02Po_GenPoNextRev>" & ex.Message)
        End Try
    End Sub

#End Region

#Region "SO_PO_STID"

    Public Function m02Po_SoPoDetSTIDExists(ByVal pPoDetCode As Integer) As Boolean
        m02Po_SoPoDetSTIDExists = False
        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT 1 FROM m02SoPoDet_STID WHERE PoDetCode=" & pPoDetCode)
        If RowCount(dsTmp) > 0 Then
            m02Po_SoPoDetSTIDExists = True
        End If

        dsTmp.Clear()
        dsTmp.Dispose()
    End Function

    Public Sub m02Po_SyncStockInfoToSo(ByVal pPoDetCode As Integer, ByVal pStockID As String, ByVal pDescription As String)
        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m02SoPoDet_STID WHERE PoDetCode=" & pPoDetCode)

        If RowCount(dsTmp) > 0 Then
            Dim conn As New SqlConnection(vpConnStr)

            Try
                Dim strSql As String = " UPDATE m02SODet SET " &
                                            " RefType=@txtDRefType , " &
                                            " Description=@txtDDescription , " &
                                            " ItemCode=@txtDPartNo, " &
                                            " LastAddEditDate=GetDate()," &
                                            " LastAddEditStaff=@txtLastAddEditStaff " &
                                            " WHERE Code =@Code "

                ' Establish Connection
                conn.Open()

                Dim dsFieldLength As New DataSet
                dsFieldLength = pGetTableFields("m02SODet", vpConnStr)

                ' Create SQL Command
                Dim cmdSql As SqlCommand = conn.CreateCommand()
                cmdSql.CommandText = strSql

                For i = 0 To RowCount(dsTmp) - 1
                    ' Add Parameters
                    cmdSql.Parameters.Add(New SqlParameter("@txtDRefType", SqlDbType.NVarChar)).Value = Strings.Left(cls00Regional.String_Filter(pStockID), pGetFieldLength(dsFieldLength, "RefType"))
                    cmdSql.Parameters.Add(New SqlParameter("@txtDDescription", SqlDbType.NVarChar)).Value = Strings.Left(cls00Regional.String_Filter(pDescription), pGetFieldLength(dsFieldLength, "Description"))
                    cmdSql.Parameters.Add(New SqlParameter("@txtDPartNo", SqlDbType.NVarChar)).Value = Strings.Left(cls00Regional.String_Filter(cls14Stock.m14Stock_PartNo(pStockID)), pGetFieldLength(dsFieldLength, "ItemCode"))

                    cmdSql.Parameters.Add(New SqlParameter("@txtLastAddEditStaff", SqlDbType.NVarChar)).Value = Strings.Left(cls00Regional.String_Filter(vpStaffId), pGetFieldLength(dsFieldLength, "LastAddEditStaff"))
                    cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal)).Value = Val(GetDsValue(dsTmp, "SoDetCode", i))
                    ' Execute Query
                    cmdSql.ExecuteNonQuery()

                    Call cls02So.m02So_DefaultSoLedgerByStockID(Val(GetDsValue(dsTmp, "SoDetCode", i)), pStockID)
                Next
                dsFieldLength.Clear()
                dsFieldLength.Dispose()

            Catch ex As Exception
                MsgBox("<z02Po.m02Po_SyncStockInfoToSo> " & ex.Message)
            Finally
                ' Close Connection
                If (conn.State = ConnectionState.Open) Then
                    conn.Close()
                End If
            End Try

            cls00Connection.UpdateData("UPDATE m02SoPoDet_STID SET StockID='" & cls00Regional.String_Filter(pStockID) & "' WHERE PoDetCode=" & pPoDetCode)
        End If

        dsTmp.Clear()
        dsTmp.Dispose()
    End Sub

    Public Sub m02Po_SyncStockInfoToSoPoDet_STID(ByVal pPoDetCode As Integer, ByVal pPoQty As Decimal, ByVal pPoUnitOriginal As Decimal)
        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m02SoPoDet_STID WHERE PoDetCode=" & pPoDetCode)

        If RowCount(dsTmp) > 0 Then
            Dim conn As New SqlConnection(vpConnStr)

            Try
                Dim strSql As String = " UPDATE m02SoPoDet_STID SET " &
                                            " PoQty=@txtPoQty , " &
                                            " PoUnitOriginal=@txtPoUnitOriginal , " &
                                            " PoValueOriginal=@txtPoValueOriginal, " &
                                            " LastAddEditDate=GetDate()," &
                                            " LastAddEditStaff=@txtLastAddEditStaff " &
                                            " WHERE PoDetCode =@PoDetCode "

                ' Establish Connection
                conn.Open()

                Dim dsFieldLength As New DataSet
                dsFieldLength = pGetTableFields("m02SoPoDet_STID", vpConnStr)

                ' Create SQL Command
                Dim cmdSql As SqlCommand = conn.CreateCommand()
                cmdSql.CommandText = strSql

                For i = 0 To RowCount(dsTmp) - 1
                    ' Add Parameters
                    cmdSql.Parameters.Add(New SqlParameter("@txtPoQty", SqlDbType.Decimal)).Value = pPoQty
                    cmdSql.Parameters.Add(New SqlParameter("@txtPoUnitOriginal", SqlDbType.Decimal)).Value = pPoUnitOriginal
                    cmdSql.Parameters.Add(New SqlParameter("@txtPoValueOriginal", SqlDbType.Decimal)).Value = pPoQty * pPoUnitOriginal

                    cmdSql.Parameters.Add(New SqlParameter("@txtLastAddEditStaff", SqlDbType.NVarChar)).Value = Strings.Left(cls00Regional.String_Filter(vpStaffId), pGetFieldLength(dsFieldLength, "LastAddEditStaff"))
                    cmdSql.Parameters.Add(New SqlParameter("@PoDetCode", SqlDbType.Decimal)).Value = pPoDetCode
                    ' Execute Query
                    cmdSql.ExecuteNonQuery()
                Next
                dsFieldLength.Clear()
                dsFieldLength.Dispose()

            Catch ex As Exception
                MsgBox("<z02Po.m02Po_SyncStockInfoToSoPoDet_STID> " & ex.Message)
            Finally
                ' Close Connection
                If (conn.State = ConnectionState.Open) Then
                    conn.Close()
                End If
            End Try
        End If

        dsTmp.Clear()
        dsTmp.Dispose()
    End Sub

    Public Function m02Po_ItemReplacement(ByVal pCode As Decimal, ByVal pNewStockID As String, ByVal pNewPartNo As String,
                                          ByVal pNewDescription As String, ByVal pReplaceQuantity As Decimal, ByVal pLink As String,
                                          Optional pNewSupplierConfirmDetCode As Decimal = 0) As Boolean

        m02Po_ItemReplacement = False

        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m02PoDet WHERE CODE=" & pCode)

        If vpMod0732 And vppPoDocumentRevLog And vppItemReplacementLog Then
                cls02Po.m02Po_GenPoNextRev(GetDsValue(dsTmp, "PONumber"))
            End If

        If RowCount(dsTmp) > 0 Then
            Dim ds02Po As DataSet = cls00Connection.getDataSet("SELECT * FROM m02Po WHERE PoNumber='" & cls00Regional.String_Filter(GetDsValue(dsTmp, "PoNumber")) & "'")
            If GetDsValue(ds02Po, "PostStatus") = "P" Then Call Update_PURODet(ds02Po, dsTmp, "R", 0)

            Dim dsFieldLength As DataSet = pGetTableFields("m02PoDet", vpConnStr)

            Dim NewStockID As String = Strings.Left(pNewStockID, pGetFieldLength(dsFieldLength, "RefType"))
            Dim NewPartNo As String = Strings.Left(pNewStockID, pGetFieldLength(dsFieldLength, "PartNo"))
            Dim NewDescription As String = Strings.Left(pNewDescription, pGetFieldLength(dsFieldLength, "Description"))

            Dim NewPoCode As Decimal = 0

            If pReplaceQuantity = Val(GetDsValue(dsTmp, "QuantityOrder")) Then
                NewPoCode = pCode
                Dim oriregtype As String = ""
                If vppRemainOriginalQuoteStockID Then
                    oriregtype = GetDsValue(dsTmp, "OrigRefType")
                    If oriregtype.Trim = "" Then
                        oriregtype = ",OrigRefType=N'" & cls00Regional.String_Filter(GetDsValue(dsTmp, "RefType")) & "' "
                    Else
                        oriregtype = ""
                    End If
                Else
                    oriregtype = ",OrigRefType=N'" & cls00Regional.String_Filter(GetDsValue(dsTmp, "RefType")) & "' "
                End If

                cls00Connection.UpdateData("UPDATE m02PoDet SET RefType=N'" & cls00Regional.String_Filter(NewStockID) & "', " &
                                           "PartNo=N'" & cls00Regional.String_Filter(NewPartNo) & "', " &
                                           "Description=N'" & cls00Regional.String_Filter(NewDescription) & "' " &
                                        oriregtype &
                                           "WHERE CODE=" & pCode)

                If GetDsValue(ds02Po, "PostStatus") = "P" Then Call Update_PURODet(ds02Po, dsTmp, "U", 0)
            Else
                NewPoCode = cls02Po.InitSqlCode("m02PODet", "RefType", "StaffId", vpStaffId, vpConnStr)

                Dim Sequence As String = Global.z02Po.m02Po_GetNextSequence(GetDsValue(dsTmp, "PoNumber"))

                Dim Ratio As Decimal = pReplaceQuantity / Val(GetDsValue(dsTmp, "QuantityOrder"))
                Dim QuantityOrder As Decimal = pReplaceQuantity
                Dim CutOffQtyIn As Decimal = Val(GetDsValue(dsTmp, "CutOffQtyIn")) * Ratio
                Dim CufOffGRNOValue As Decimal = Val(GetDsValue(dsTmp, "CufOffGRNOValue")) * Ratio
                Dim CutOffGRNValue As Decimal = Val(GetDsValue(dsTmp, "CutOffGRNValue")) * Ratio
                Dim GRNQuantityIn As Decimal = Val(GetDsValue(dsTmp, "GRNQuantityIn")) * Ratio
                Dim QuantityIn As Decimal = Val(GetDsValue(dsTmp, "QuantityIn")) * Ratio
                Dim QuantityBill As Decimal = Val(GetDsValue(dsTmp, "QuantityBill")) * Ratio
                Dim ValueOriginal As Decimal = Val(GetDsValue(dsTmp, "ValueOriginal")) * Ratio
                Dim AppliedBill As Decimal = Val(GetDsValue(dsTmp, "AppliedBill")) * Ratio
                Dim NoOfCarton As Decimal = Val(GetDsValue(dsTmp, "NoOfCarton")) * Ratio
                Dim CutOffQtyBilled As Decimal = Val(GetDsValue(dsTmp, "CutOffQtyBilled")) * Ratio
                Dim CufOffBilledOValue As Decimal = Val(GetDsValue(dsTmp, "CufOffBilledOValue")) * Ratio
                Dim CutOffBilledValue As Decimal = Val(GetDsValue(dsTmp, "CutOffBilledValue")) * Ratio
                Dim SuppPackQty As Decimal = Val(GetDsValue(dsTmp, "SuppPackQty")) * Ratio

                Dim strSql As String = ""
                strSql = "UPDATE m02PoDet SET " &
                                "QuantityOrder=" & Val(GetDsValue(dsTmp, "QuantityOrder")) - QuantityOrder & ", " &
                                "QuantityIn=" & Val(GetDsValue(dsTmp, "QuantityIn")) - QuantityIn & ", " &
                                "QuantityBill=" & Val(GetDsValue(dsTmp, "QuantityBill")) - QuantityBill & ", " &
                                "ValueOriginal=" & Val(GetDsValue(dsTmp, "ValueOriginal")) - ValueOriginal & ", " &
                                "AppliedBill=" & Val(GetDsValue(dsTmp, "AppliedBill")) - AppliedBill & ", " &
                                "CutOffQtyIn=" & Val(GetDsValue(dsTmp, "CutOffQtyIn")) - CutOffQtyIn & ", " &
                                "CufOffGRNOValue=" & Val(GetDsValue(dsTmp, "CufOffGRNOValue")) - CufOffGRNOValue & ", " &
                                "CutOffGRNValue=" & Val(GetDsValue(dsTmp, "CutOffGRNValue")) - CutOffGRNValue & ", " &
                                "GRNQuantityIn=" & Val(GetDsValue(dsTmp, "GRNQuantityIn")) - GRNQuantityIn & ", " &
                                "NoOfCarton=" & Val(GetDsValue(dsTmp, "NoOfCarton")) - NoOfCarton & ", " &
                                "CutOffQtyBilled=" & Val(GetDsValue(dsTmp, "CutOffQtyBilled")) - CutOffQtyBilled & ", " &
                                "CufOffBilledOValue=" & Val(GetDsValue(dsTmp, "CufOffBilledOValue")) - CufOffBilledOValue & ", " &
                                "CutOffBilledValue=" & Val(GetDsValue(dsTmp, "CutOffBilledValue")) - CutOffBilledValue & ", " &
                                "SuppPackQty=" & Val(GetDsValue(dsTmp, "SuppPackQty")) - SuppPackQty & ", " &
                                "LastAddEdit=GetDate(), " &
                                "LastAddEditStaff=N'" & cls00Regional.String_Filter(vpStaffId) & "', " &
                                "WebFlowFrom='ZS', " &
                                "WebFlowTo='ZS', " &
                                "WebEditSource='ZS', " &
                                "FlowFrom='ZS', " &
                                "FlowTo='ZS', " &
                                "EditSource='ZS' " &
                                "WHERE Code=" & pCode

                cls00Connection.UpdateData(strSql)
                Dim oriregtype As String = ""
                If vppRemainOriginalQuoteStockID Then
                    oriregtype = GetDsValue(dsTmp, "OrigRefType")
                    If oriregtype = "" Then
                        oriregtype = ",OrigRefType=Old.RefType "
                    Else
                        oriregtype = ",OrigRefType='" + oriregtype + "' "
                    End If
                Else
                    oriregtype = ",OrigRefType=Old.RefType "
                End If

                strSql = "UPDATE m02PoDet SET " &
                                "PoNumber=Old.PoNumber, " &
                                "SubCode=Old.SubCode, " &
                                "MainRefCode=Old.MainRefCode, " &
                                "RefType=N'" & cls00Regional.String_Filter(NewStockID) & "', " &
                                "BillStatus=Old.BillStatus, " &
                                "DeliverStatus=Old.DeliverStatus, " &
                                "CostCode=Old.CostCode, " &
                                "ItemCode=Old.ItemCode, " &
                                "DetailCode=Old.DetailCode, " &
                                "Sequence=N'" & cls00Regional.String_Filter(Sequence) & "', " &
                                "Description=N'" & cls00Regional.String_Filter(NewDescription) & "', " &
                                "Comments=Old.Comments, " &
                                "Currency=Old.Currency, " &
                                "QuantityOrder=" & QuantityOrder & ", " &
                                "QuantityIn=" & QuantityIn & ", " &
                                "QuantityBill=" & QuantityBill & ", " &
                                "UnitMs=Old.UnitMs, " &
                                "UnitOriginal=Old.UnitOriginal, " &
                                "ValueOriginal=" & ValueOriginal & ", " &
                                "AppliedBill=" & AppliedBill & ", " &
                                "LedgerCode=Old.LedgerCode, " &
                                "LedgerName=Old.LedgerName, " &
                                "SubType=Old.SubType, " &
                                "DiscP=Old.DiscP, " &
                                "MatrixCode=Old.MatrixCode, " &
                                "Level=Old.Level, " &
                                "Col1=Old.Col1, " &
                                "Col2=Old.Col2, " &
                                "Col3=Old.Col3, " &
                                "Col4=Old.Col4, " &
                                "Col5=Old.Col5, " &
                                "Col6=Old.Col6, " &
                                "SubContractID=Old.SubContractID, " &
                                "JobOrder=Old.JobOrder, " &
                                "ProspectID=Old.ProspectID, " &
                                "PartNo=N'" & cls00Regional.String_Filter(NewPartNo) & "', " &
                                "Source=Old.Source, " &
                                "VendPartNo=Old.VendPartNo, " &
                                "staffid=N'" & cls00Regional.String_Filter(vpStaffId) & "', " &
                                "LastAddEdit=GetDate(), " &
                                "EntryDate=GetDate(), " &
                                "LastAddEditStaff=N'" & cls00Regional.String_Filter(vpStaffId) & "', " &
                                "GroupID=Old.GroupID, " &
                                "DetailID=Old.DetailID, " &
                                "GrpDetName=Old.GrpDetName, " &
                                "SubLedgerCode=Old.SubLedgerCode, " &
                                "PrNo=Old.PrNo, " &
                                "PRSql=Old.PRSql, " &
                                "PRRequiredDate=Old.PRRequiredDate, " &
                                "SupplierPartNo=Old.SupplierPartNo, " &
                                "CutOffQtyIn=" & CutOffQtyIn & ", " &
                                "CufOffGRNOValue=" & CufOffGRNOValue & ", " &
                                "CutOffGRNValue=" & CutOffGRNValue & ", " &
                                "GRNQuantityIn=" & GRNQuantityIn & ", " &
                                "RequestedBy=Old.RequestedBy, " &
                                "RefSQLCode=Old.RefSQLCode, " &
                                "RefDocNo=Old.RefDocNo, " &
                                "WebCreateDeviceID=Old.WebCreateDeviceID, " &
                                "WebCreateSource=Old.WebCreateSource, " &
                                "WebFlowFrom=Old.WebFlowFrom, " &
                                "WebFlowTo=Old.WebFlowTo, " &
                                "WebEditSource=Old.WebEditSource, " &
                                "WebDeleteStatus=Old.WebDeleteStatus, " &
                                "WebLastEditDevice=Old.WebLastEditDevice, " &
                                "CreateDeviceID=Old.CreateDeviceID, " &
                                "CreateSource=Old.CreateSource, " &
                                "FlowFrom=Old.FlowFrom, " &
                                "FlowTo=Old.FlowTo, " &
                                "EditSource=Old.EditSource, " &
                                "DeleteStatus=Old.DeleteStatus, " &
                                "LastEditDevice=Old.LastEditDevice, " &
                                "NoOfCarton=" & NoOfCarton & ", " &
                                "SplitStock=Old.SplitStock, " &
                                "SplitCode=Old.SplitCode, " &
                                "SpecialPrice=Old.SpecialPrice, " &
                                "CutOffQtyBilled=" & CutOffQtyBilled & ", " &
                                "CufOffBilledOValue=" & CufOffBilledOValue & ", " &
                                "CutOffBilledValue=" & CutOffBilledValue & ", " &
                                "SuppPackQty=" & SuppPackQty & ", " &
                                "Brand=Old.Brand, " &
                                "BrandDesc=Old.BrandDesc, " &
                                "Origin=Old.Origin, " &
                                "UnitWeight=Old.UnitWeight " &
                             oriregtype &
                                "FROM (SELECT * FROM m02PoDet WHERE CODE=" & pCode & ") Old " &
                                "WHERE m02PoDet.Code=" & NewPoCode

                cls00Connection.UpdateData(strSql)

                Dim dsUpdate As DataSet = cls00Connection.getDataSet("SELECT * FROM m02PoDet WHERE CODE IN (" & pCode & "," & NewPoCode & ")")
                If GetDsValue(ds02Po, "PostStatus") = "P" Then Call Update_PURODet(ds02Po, dsUpdate, "U", 0)
                If GetDsValue(ds02Po, "PostStatus") = "P" Then Call Update_PURODet(ds02Po, dsUpdate, "U", 1)
                dsUpdate.Clear()
                dsUpdate.Dispose()

                If pNewSupplierConfirmDetCode <> 0 Then
                    cls00Connection.UpdateData("UPDATE m14SupplierConfirmDet SET PoSQLCode=" & NewPoCode & " WHERE CODE=" & pNewSupplierConfirmDetCode)
                End If
            End If
            If vppItemReplacementLog Then
                Call Global.z02Po.pInsertPoRevLog("REPLACEADD", NewPoCode, pReplaceQuantity)
                Call Global.z02Po.pInsertPoRevLog("UPDATE ADD", pCode, pReplaceQuantity)
            End If

            If pLink = "SC" Or pLink = "PO" Then
                Call cls02So.m02So_ItemReplacement(Val(GetDsValue(dsTmp, "RefSQLCode")), pNewStockID, pNewPartNo, pNewDescription, pReplaceQuantity, pLink, pCode, NewPoCode, pNewSupplierConfirmDetCode)
            End If

            dsFieldLength.Clear()
            dsFieldLength.Dispose()

            ds02Po.Clear()
            ds02Po.Dispose()
        End If

        dsTmp.Clear()
        dsTmp.Dispose()

        m02Po_ItemReplacement = True

    End Function

#End Region

    Public Sub UpdateEmptyDetailSequence()
        Dim strSql As String = "
            UPDATE X SET X.SEQUENCE=LEFT(S.SEQ, 3) + '-' + RIGHT(S.SEQ, 3) FROM m02PoDet X INNER JOIN 
            (
                SELECT  
                A.code, A.PoNumber,
                RIGHT('000000' + CONVERT(NVARCHAR(10), CONVERT(DECIMAL(6, 0),CASE WHEN ISNUMERIC(B.maxSeq)=1 THEN B.maxSeq ELSE 0 END + ISNULL(C.SequenceJump, 10)*(ROW_NUMBER() OVER(PARTITION BY A.PoNumber ORDER BY A.PoNumber)))), 6) AS SEQ
                    FROM m02PoDet A 
                INNER JOIN (SELECT REPLACE(ISNULL(MAX(SEQUENCE), '0'), '-', '') maxSeq, PoNumber FROM m02PoDet GROUP BY PoNumber) B ON A.PoNumber=B.PoNumber
                INNER JOIN m02Po C ON A.PoNumber=C.PoNumber
                WHERE ISNULL(A.Sequence, '')=''
            ) S ON X.code=S.code
            WHERE ISNULL(X.Sequence, '')=''"
        cls00Connection.UpdateData(strSql)
    End Sub


End Class
