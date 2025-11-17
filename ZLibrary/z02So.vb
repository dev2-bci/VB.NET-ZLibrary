Imports ZLibrary
Imports ZSelection
Imports System.Data.SqlClient

Public Class z02So
    Public Sub m02So_Bill(ByVal pSoNumber As String, ByVal pRefType As String, ByVal pQuantity As Double, ByVal pValue As Double,
    Optional ByVal pSubCode As String = "", Optional ByVal pCode As Double = 0, Optional ByVal pSourceCompany As String = "")
        Dim strSql As String = ""
        Dim connStr As String = vpConnStr
        Try

            If pSourceCompany.Trim <> "" Then
                cls00Connection.setConnStr(vpSqlServer, pSourceCompany)
                If vpConnStrComp.Trim <> "" Then
                    vpConnStr = vpConnStrComp
                End If
            End If

            'Quantity Bill
            If pCode = 0 Then
                strSql = strSql & "Update  m02Sodet set QuantityBill = 0 WHERE " &
                    "SoNumber = '" & cls00Regional.String_Filter(pSoNumber) & "' AND " &
                    "RefType = '" & cls00Regional.String_Filter(pRefType) & "' AND QuantityBill IS NULL" & vbCrLf & vbCrLf

                strSql = strSql & "Update  m02SoDet SET quantityBill =(select isnull(SUM(isnull(b.quantity,0)),0) FROM " &
                    "[" & vpSqlDatabase & "].dbo.m02Sales A ,[" & vpSqlDatabase & "].dbo.m02SalesDet B WHERE a.VoucherNumber=b.VoucherNumber " &
                    " And b.SoNumber = m02SoDet.SONumber And b.RefType=m02SoDet.RefType And a.PostStatus='P' ) from " &
                    " m02SoDet where m02SoDet.SoNumber  = '" & cls00Regional.String_Filter(pSoNumber) & "' and " &
                    " m02SoDet.RefType  = '" & cls00Regional.String_Filter(pRefType) & "' and m02SoDet.SubCode Like '" & pSubCode & "%' " & vbCrLf & vbCrLf
            Else
                strSql = strSql & "Update  m02Sodet set QuantityBill = 0 WHERE " &
                    "Code = " & pCode & " AND QuantityBill IS NULL" & vbCrLf & vbCrLf

                strSql = strSql & "Update  m02SoDet SET quantityBill =(select ISNULL (sum(isnull(B.quantity,0)),0) as QuantityBill from " &
                    " [" & vpSqlDatabase & "].dbo.m02Sales A inner join [" & vpSqlDatabase & "].dbo.m02SalesDet B on A.VoucherNumber =B.VoucherNumber " &
                    " where B.SoCode =m02SoDet.code  And A.PostStatus ='P' ) from m02SoDet where m02SoDet.Code=" & pCode & vbCrLf & vbCrLf
            End If

            'Bill Status
            strSql = strSql & "Update m02So set BillStatus = 'Y', AST = 'P' WHERE " &
                "SoNumber = '" & cls00Regional.String_Filter(pSoNumber) & "' AND " &
                "SoNumber NOT IN " &
                "(SELECT SoNumber from m02Sodet WHERE SoNumber = '" & cls00Regional.String_Filter(pSoNumber) & "' AND " &
                " QuantityOrder <> QuantityBill)" & vbCrLf & vbCrLf

            strSql = strSql & "Update m02So set BillStatus = 'O', AST = 'O' WHERE " &
                "SoNumber = '" & cls00Regional.String_Filter(pSoNumber) & "' AND " &
                "SoNumber IN " &
                "(SELECT SoNumber from m02Sodet WHERE SoNumber = '" & cls00Regional.String_Filter(pSoNumber) & "' AND " &
                " QuantityOrder <> QuantityBill)" & vbCrLf & vbCrLf

            'Bill Original, Balance Original
            strSql = strSql & "Update m02SoDet SET AppliedBill = (SELECT SUM(B.ValueOriginal) FROM [" & vpSqlDatabase & "].dbo.m02Sales A,[" & vpSqlDatabase & "].dbo.m02SalesDet B " &
                "WHERE A.VoucherNumber=B.VoucherNumber AND B.SoNumber = '" & cls00Regional.String_Filter(pSoNumber) & "' " &
                "AND A.PostStatus='P' AND B.SoCode=m02SoDet.Code) WHERE SoNumber = '" & cls00Regional.String_Filter(pSoNumber) & "' " & vbCrLf & vbCrLf

            strSql = strSql & "Update m02SoDet SET AppliedBill = 0 WHERE AppliedBill IS NULL AND SoNumber = '" & cls00Regional.String_Filter(pSoNumber) & "' " & vbCrLf & vbCrLf

            strSql = strSql & "Update m02So SET BillOriginal = (SELECT SUM(B.ValueOriginal) FROM [" & vpSqlDatabase & "].dbo.m02Sales A ,[" & vpSqlDatabase & "].dbo.m02SalesDet B " &
            "WHERE A.VoucherNumber=B.VoucherNumber AND B.SoNumber = '" & cls00Regional.String_Filter(pSoNumber) & "' " &
            "AND A.PostStatus='P' And B.SubCode <> 'DEPO') WHERE SoNumber = '" & cls00Regional.String_Filter(pSoNumber) & "' " & vbCrLf & vbCrLf

            strSql = strSql & "Update m02So SET BillOriginal = 0 WHERE BillOriginal IS NULL AND SoNumber = '" & cls00Regional.String_Filter(pSoNumber) & "' " & vbCrLf & vbCrLf
            strSql = strSql & "Update m02So SET BalanceOriginal=ValueOriginal-BillOriginal WHERE SoNumber = '" & cls00Regional.String_Filter(pSoNumber) & "' " & vbCrLf & vbCrLf

            cls00Connection.UpdateData(strSql)

            Call cls14Stock.m14Stock_BkOrder_Recal(pRefType)
        Catch ex As Exception
            Throw ex
        Finally
            vpConnStr = connStr
        End Try
    End Sub

    Public Sub QuoteCommitQuantity_AR(ByVal pCode As Decimal)
        Try
            cls00Connection.UpdateData("UPDATE m02QuoteDet SET CommitQty=(SELECT SUM(Quantity) FROM m02SalesDet WHERE SoCode=" & pCode & " AND SrcModule='QUOTE' AND VoucherNumber IN (SELECT VoucherNumber FROM m02Sales WHERE PostStatus='P')) WHERE CODE=" & pCode)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub QuoteCommitQuantity_SO(ByVal pCode As Decimal)
        cls00Connection.UpdateData("UPDATE m02QuoteDet SET CommitQty=(SELECT SUM(QuantityOrder) FROM m02SoDet WHERE SrcSqlCode=" & pCode & " AND SrcModule='QUOTE' AND SoNumber IN (SELECT SoNumber FROM m02So WHERE PostStatus='P')) WHERE CODE=" & pCode)
    End Sub

    Public Sub m02SO_Process_AsPerDate(ByVal pAsPerDate As String)
        Try
            If cls00Regional.Date_Valid(pAsPerDate) = False Then Exit Sub
            Dim DicPara As New Dictionary(Of String, Object)
            DicPara.Add("DateTime#@CutOffDate", CDate(pAsPerDate))
            cls00SPF.ExecuteProc("sp02_SO_Process_CutOffDate", DicPara)
            DicPara.Clear() : DicPara = Nothing
        Catch ex As Exception
            MsgBox("<z02SO.m02SO_Process_AsPerDate>" & ex.Message)
        End Try
    End Sub

    Public Sub m02SO_Process_AsPerDate_IncludeUnpostInvoice(ByVal pAsPerDate As String)
        Try
            If cls00Regional.Date_Valid(pAsPerDate) = False Then Exit Sub
            Dim strSql As String = "UPDATE m02SoDet SET CutOffQtyBill = 0"
            cls00Connection.UpdateData(strSql)

            strSql = "UPDATE m02SoDet SET CutOffQtyBill = B.QtyBill " & _
                     "FROM m02SoDet A INNER JOIN " & _
                     "(SELECT A.SoNumber, IsNull(SUM(C.Quantity), 0) AS QtyBill, A.Code FROM m02SoDet A " & _
                         "LEFT OUTER JOIN m02So B ON A.SoNumber = B.SoNumber " & _
                         "LEFT OUTER JOIN m02SalesDet C ON A.RefType = C.RefType AND A.Code = C.SoCode " & _
                         "LEFT OUTER JOIN m02Sales D ON C.VoucherNumber = D.VoucherNumber AND D.SalesDate <= CONVERT(DATE,'" & pAsPerDate & "',103) AND (D.PostStatus = 'P' Or D.PostStatus = 'O') " & _
                     "WHERE B.PostStatus = 'P' " & _
                     "GROUP BY A.SoNumber, A.Code) As B " & _
                     "ON A.Code = B.Code "
            cls00Connection.UpdateData(strSql)
        Catch ex As Exception
            MsgBox("<z02SO.m02SO_Process_AsPerDate_IncludeUnpostInvoice>" & ex.Message)
        End Try
    End Sub

    Public Sub m02SO_BackUpSoDetDel(ByVal pCondition As String)
        Dim vDs33Setup As DataSet = cls00Connection.getDataSet("select * from m33Setup ")
        If RowCount(vDs33Setup) Then
            If GetDsValue(vDs33Setup, "TraceOrderDetailsDeleteAction") = "True" Then
                Dim strSql As String = "insert into m02SoDet_DelBk(SoNumber,SubCode,MainRefCode,RefType,BillStatus,DeliverStatus,CostCode,ItemCode,DetailCode,Sequence,Description,Comments,Currency,QuantityOrder,QuantityIn,QuantityBill,UnitMs,UnitOriginal,ValueOriginal,AppliedBill,LedgerCode,LedgerName,Code,SubType,DiscP,MatrixCode,Level,Col1,Col2,Col3,Col4,Col5,Col6,EntryStaff,EntryDate,LastAddEditStaff,LastAddEditDate,KSt,MenuGroupID,MenuGroupName,MenuItemID,MenuItemDesc,FoodItemDesc,SubLedgerCode,SourceSQLID,POSQLCode,PONumber,MenuOrderID,EventDescrip1,NoDel,EventDate,EventTime,VendorID,OrderQty,OrderUnitMs,OrderCurr,OrderOrigPrice,OrderDiscP,OrderOrigValue,OrderEditStaff,OrderEditDate,NoOfCarton,WebCode,PhaseNo,CutOffQtyBill,ShipQty,DeliveryDate,DeliveryTime,CollectionDate,CollectionTime,EC,ClientTasteInstr,DelStaff,DelDate) select SoNumber,SubCode,MainRefCode,RefType,BillStatus,DeliverStatus,CostCode,ItemCode,DetailCode,Sequence,Description,Comments,Currency,QuantityOrder,QuantityIn,QuantityBill,UnitMs,UnitOriginal,ValueOriginal,AppliedBill,LedgerCode,LedgerName,Code,SubType,DiscP,MatrixCode,Level,Col1,Col2,Col3,Col4,Col5,Col6,EntryStaff,EntryDate,LastAddEditStaff,LastAddEditDate,KSt,MenuGroupID,MenuGroupName,MenuItemID,MenuItemDesc,FoodItemDesc,SubLedgerCode,SourceSQLID,POSQLCode,PONumber,MenuOrderID,EventDescrip1,NoDel,EventDate,EventTime,VendorID,OrderQty,OrderUnitMs,OrderCurr,OrderOrigPrice,OrderDiscP,OrderOrigValue,OrderEditStaff,OrderEditDate,NoOfCarton,WebCode,PhaseNo,CutOffQtyBill,ShipQty,DeliveryDate,DeliveryTime,CollectionDate,CollectionTime,EC,ClientTasteInstr,'" & vpStaffId & "' as DelStaff,GETDATE() as DelDate from m02SoDet " & pCondition
                cls00Connection.UpdateData(strSql)
            End If
        End If
        vDs33Setup.Clear()
        vDs33Setup.Dispose()
    End Sub

    Public Function GetPorintCounter(ByVal pVoucherNumber As String) As String
        Dim LSsql As String, LRs02Sales As New DataSet
        LSsql = "SELECT PrintCounter FROM m02So WHERE SoNumber = '" & pVoucherNumber & "' "
        LRs02Sales = cls00Connection.getDataSet(LSsql)
        If RowCount(LRs02Sales) > 0 Then
            GetPorintCounter = GetDsValue(LRs02Sales, "PrintCounter")
        Else
            GetPorintCounter = 0
        End If
        LRs02Sales.Clear()
        LRs02Sales.Dispose()
    End Function

    Public Sub m02So_DefaultSoLedgerByStockID(ByVal pSoDetCode As Integer, ByVal pStockID As String)
        Dim vLedgerCode As String = "", vLedgerName As String = "", vSubLedgerCode As String = ""
        Dim vSoNumber As String = m02So_GetSoNumberByDetCode(pSoDetCode)
        If vSoNumber = "" Then Exit Sub

        Dim dsTemp As DataSet = cls00Connection.getDataSet("select A.*,B.LedgerName from m03CompanyDefaultLedger A left join m02ChartOfAccounts B on A.Ledger=B.LedgerCode  where A.CompanyID in (select CustCode from m02So where SoNumber=N'" & cls00Regional.String_Filter(vSoNumber) & "' AND ContactType='COMPANY') AND A.Module='QUOT'")
        If RowCount(dsTemp) > 0 Then
            vLedgerCode = GetDsValue(dsTemp, "Ledger")
            vLedgerName = GetDsValue(dsTemp, "LedgerName")
            vSubLedgerCode = GetDsValue(dsTemp, "SubLedger")

            dsTemp.Clear()
        Else
            If cls14Stock.m14Stock_SsLdgr(vSoNumber) <> "" Then
                vLedgerCode = cls14Stock.m14Stock_SsLdgr(vSoNumber)
                vSubLedgerCode = cls14Stock.m14Stock_Sssuld(vSoNumber)
            Else
                vLedgerCode = vppLedgerStockSales
                dsTemp = cls00Connection.getDataSet("SELECT LedgerCode, LedgerName,Gst,SubLedgerCode FROM m02ChartOfAccounts WHERE LedgerCode = '" & cls00Regional.String_Filter(vLedgerCode) & "'")
                If RowCount(dsTemp) > 0 Then
                    vLedgerName = GetDsValue(dsTemp, "LedgerName")
                    vSubLedgerCode = GetDsValue(dsTemp, "SubLedgerCode")
                End If
            End If
        End If

        cls00Connection.UpdateData("UPDATE m02SoDet SET LedgerCode='" & cls00Regional.String_Filter(vLedgerCode) & "', " & _
                                            " LedgerName='" & cls00Regional.String_Filter(vLedgerName) & "', " & _
                                            " SubLedgerCode='" & cls00Regional.String_Filter(vSubLedgerCode) & "' " & _
                                            " WHERE Code=" & pSoDetCode)

    End Sub

    Public Function m02So_GetSoNumberByDetCode(ByVal pSoDetCode As Integer) As String
        m02So_GetSoNumberByDetCode = ""
        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT SoNumber FROM m02SoDet WHERE Code=" & pSoDetCode)
        If RowCount(dsTmp) > 0 Then
            m02So_GetSoNumberByDetCode = GetDsValue(dsTmp, "SoNumber")
        End If

        dsTmp.Clear()
        dsTmp.Dispose()
    End Function

    Public Sub PostSoToPickList(ByVal pDsHeader As DataSet, ByVal pDsDetail As DataSet, ByVal pAction As String, ByVal i As Integer)
        Try
            If Not vppUpdatePostSoToPickList Or GetDsValue(pDsHeader, "ChkExport") = "True" Then Exit Sub

            If pAction = "U" Then
                If Val(GetDsValue(pDsDetail, "QuantityOrder", i)) <= 0 Then Exit Sub
                Using dsExist As DataSet = cls00Connection.getDataSet("SELECT * FROM m14StkPickListDet WHERE SourceSQLID=" & Val(GetDsValue(pDsDetail, "Code", i)) & " " &
                                                                    "AND VoucherNumber=N'" & GetDsValue(pDsHeader, "SoNumber") & "' ")
                    If RowCount(dsExist) > 0 Then Exit Sub
                End Using

                Dim strSql As String = "Insert into m14StkPickListDet(VoucherNumber,StockId,Barcode,PartNo,Descrip1,OrdQty,UnitOriginal,ValueOriginal,UnitMs
                                    ,Source,SourceSQLID,NoOfCarton,IsFullCarton,EntryStaff,EntryDate,LastEditStaff,LastEditDate) 
                                    values(@txtVoucherNumber,@txtStockId,@txtBarcode,@txtPartNo,@txtDescrip1,@txtOrdQty ,@txtUnitOriginal ,@txtValueOriginal ,@txtUnitMs 
                                    ,@txtSource ,@txtSourceSQLID ,@txtNoOfCarton ,@txtIsFullCarton ,@txtStaffID ,GetDate(),@txtStaffID,GetDate()) "

                'Establish Connection
                Dim conn As New SqlConnection(vpConnStr)
                conn.Open()

                Dim dsFieldLength As New DataSet
                dsFieldLength = pGetTableFields("m14StkPickListDet", vpConnStr)

                ' Create SQL Command
                Dim cmdSql As SqlCommand = conn.CreateCommand()
                cmdSql.CommandText = strSql

                ' Add Command Parameters 
                cmdSql.Parameters.Add(New SqlParameter("@txtVoucherNumber", SqlDbType.NVarChar))
                cmdSql.Parameters.Add(New SqlParameter("@txtStockId", SqlDbType.NVarChar))
                cmdSql.Parameters.Add(New SqlParameter("@txtBarcode", SqlDbType.NVarChar))
                cmdSql.Parameters.Add(New SqlParameter("@txtPartNo", SqlDbType.NVarChar))
                cmdSql.Parameters.Add(New SqlParameter("@txtDescrip1", SqlDbType.NVarChar))
                cmdSql.Parameters.Add(New SqlParameter("@txtOrdQty", SqlDbType.Decimal))
                cmdSql.Parameters.Add(New SqlParameter("@txtUnitOriginal", SqlDbType.Decimal))
                cmdSql.Parameters.Add(New SqlParameter("@txtValueOriginal", SqlDbType.Decimal))
                cmdSql.Parameters.Add(New SqlParameter("@txtUnitMs", SqlDbType.NVarChar))
                cmdSql.Parameters.Add(New SqlParameter("@txtSource", SqlDbType.NVarChar))
                cmdSql.Parameters.Add(New SqlParameter("@txtSourceSQLID", SqlDbType.Decimal))
                cmdSql.Parameters.Add(New SqlParameter("@txtNoOfCarton", SqlDbType.Decimal))
                cmdSql.Parameters.Add(New SqlParameter("@txtIsFullCarton", SqlDbType.Bit))

                cmdSql.Parameters.Add(New SqlParameter("@txtStaffID", SqlDbType.NVarChar))

                Dim Barcode As String = "", PartNo As String = "", UnitMs As String = ""
                Dim ds14Stock As DataSet = cls00Connection.getDataSet("SELECT Barcode, PartNo, UnitMs FROM m14Stock WHERE StockID=N'" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", i)) & "'")
                If RowCount(ds14Stock) > 0 Then
                    Barcode = GetDsValue(ds14Stock, "Barcode")
                    PartNo = GetDsValue(ds14Stock, "PartNo")
                    UnitMs = GetDsValue(ds14Stock, "UnitMs")
                End If

                ' Set Parameter Values
                If vppSoSplitIfNotFullCarton AndAlso Val(GetDsValue(pDsDetail, "NoOfCarton", i)) Mod 1 <> 0 Then
                    Dim PartCartonRate As Decimal = (Val(GetDsValue(pDsDetail, "NoOfCarton", i)) Mod 1) / Val(GetDsValue(pDsDetail, "NoOfCarton", i))
                    Dim FullCartonRate As Decimal = 1 - PartCartonRate

                    cmdSql.Parameters("@txtVoucherNumber").Value = Strings.Left(GetDsValue(pDsHeader, "SoNumber"), pGetFieldLength(dsFieldLength, "VoucherNumber"))
                    cmdSql.Parameters("@txtStockId").Value = Strings.Left(GetDsValue(pDsDetail, "RefType", i), pGetFieldLength(dsFieldLength, "StockId"))
                    cmdSql.Parameters("@txtBarcode").Value = Strings.Left(Barcode, pGetFieldLength(dsFieldLength, "Barcode"))
                    cmdSql.Parameters("@txtPartNo").Value = Strings.Left(PartNo, pGetFieldLength(dsFieldLength, "PartNo"))
                    cmdSql.Parameters("@txtDescrip1").Value = Strings.Left(GetDsValue(pDsDetail, "Description", i), pGetFieldLength(dsFieldLength, "Descrip1"))
                    cmdSql.Parameters("@txtOrdQty").Value = Val(GetDsValue(pDsDetail, "QuantityOrder", i)) * PartCartonRate
                    cmdSql.Parameters("@txtUnitOriginal").Value = Val(GetDsValue(pDsDetail, "UnitOriginal", i))
                    cmdSql.Parameters("@txtValueOriginal").Value = Val(GetDsValue(pDsDetail, "ValueOriginal", i)) * PartCartonRate
                    cmdSql.Parameters("@txtUnitMs").Value = Strings.Left(UnitMs, pGetFieldLength(dsFieldLength, "UnitMs"))
                    cmdSql.Parameters("@txtSource").Value = "ARSO"
                    cmdSql.Parameters("@txtSourceSQLID").Value = Val(GetDsValue(pDsDetail, "Code", i))
                    cmdSql.Parameters("@txtNoOfCarton").Value = Val(GetDsValue(pDsDetail, "NoOfCarton", i)) * PartCartonRate
                    cmdSql.Parameters("@txtIsFullCarton").Value = 0

                    cmdSql.Parameters("@txtStaffID").Value = Strings.Left(vpStaffId, pGetFieldLength(dsFieldLength, "EntryStaff"))

                    ' Execute Query
                    cmdSql.ExecuteNonQuery()

                    If FullCartonRate > 0 Then
                        cmdSql.Parameters("@txtVoucherNumber").Value = Strings.Left(GetDsValue(pDsHeader, "SoNumber"), pGetFieldLength(dsFieldLength, "VoucherNumber"))
                        cmdSql.Parameters("@txtStockId").Value = Strings.Left(GetDsValue(pDsDetail, "RefType", i), pGetFieldLength(dsFieldLength, "StockId"))
                        cmdSql.Parameters("@txtBarcode").Value = Strings.Left(Barcode, pGetFieldLength(dsFieldLength, "Barcode"))
                        cmdSql.Parameters("@txtPartNo").Value = Strings.Left(PartNo, pGetFieldLength(dsFieldLength, "PartNo"))
                        cmdSql.Parameters("@txtDescrip1").Value = Strings.Left(GetDsValue(pDsDetail, "Description", i), pGetFieldLength(dsFieldLength, "Descrip1"))
                        cmdSql.Parameters("@txtOrdQty").Value = Val(GetDsValue(pDsDetail, "QuantityOrder", i)) * FullCartonRate
                        cmdSql.Parameters("@txtUnitOriginal").Value = Val(GetDsValue(pDsDetail, "UnitOriginal", i))
                        cmdSql.Parameters("@txtValueOriginal").Value = Val(GetDsValue(pDsDetail, "ValueOriginal", i)) * FullCartonRate
                        cmdSql.Parameters("@txtUnitMs").Value = Strings.Left(UnitMs, pGetFieldLength(dsFieldLength, "UnitMs"))
                        cmdSql.Parameters("@txtSource").Value = "ARSO"
                        cmdSql.Parameters("@txtSourceSQLID").Value = Val(GetDsValue(pDsDetail, "Code", i))
                        cmdSql.Parameters("@txtNoOfCarton").Value = Val(GetDsValue(pDsDetail, "NoOfCarton", i)) * FullCartonRate
                        cmdSql.Parameters("@txtIsFullCarton").Value = 1

                        cmdSql.Parameters("@txtStaffID").Value = Strings.Left(vpStaffId, pGetFieldLength(dsFieldLength, "EntryStaff"))

                        ' Execute Query
                        cmdSql.ExecuteNonQuery()
                    End If
                Else
                    cmdSql.Parameters("@txtVoucherNumber").Value = Strings.Left(GetDsValue(pDsHeader, "SoNumber"), pGetFieldLength(dsFieldLength, "VoucherNumber"))
                    cmdSql.Parameters("@txtStockId").Value = Strings.Left(GetDsValue(pDsDetail, "RefType", i), pGetFieldLength(dsFieldLength, "StockId"))
                    cmdSql.Parameters("@txtBarcode").Value = Strings.Left(Barcode, pGetFieldLength(dsFieldLength, "Barcode"))
                    cmdSql.Parameters("@txtPartNo").Value = Strings.Left(PartNo, pGetFieldLength(dsFieldLength, "PartNo"))
                    cmdSql.Parameters("@txtDescrip1").Value = Strings.Left(GetDsValue(pDsDetail, "Description", i), pGetFieldLength(dsFieldLength, "Descrip1"))
                    cmdSql.Parameters("@txtOrdQty").Value = Val(GetDsValue(pDsDetail, "QuantityOrder", i))
                    cmdSql.Parameters("@txtUnitOriginal").Value = Val(GetDsValue(pDsDetail, "UnitOriginal", i))
                    cmdSql.Parameters("@txtValueOriginal").Value = Val(GetDsValue(pDsDetail, "ValueOriginal", i))
                    cmdSql.Parameters("@txtUnitMs").Value = Strings.Left(UnitMs, pGetFieldLength(dsFieldLength, "UnitMs"))
                    cmdSql.Parameters("@txtSource").Value = "ARSO"
                    cmdSql.Parameters("@txtSourceSQLID").Value = Val(GetDsValue(pDsDetail, "Code", i))
                    cmdSql.Parameters("@txtNoOfCarton").Value = Val(GetDsValue(pDsDetail, "NoOfCarton", i))
                    cmdSql.Parameters("@txtIsFullCarton").Value = 1

                    cmdSql.Parameters("@txtStaffID").Value = Strings.Left(vpStaffId, pGetFieldLength(dsFieldLength, "EntryStaff"))

                    ' Execute Query
                    cmdSql.ExecuteNonQuery()
                End If
                Call cls00Common.pProcessNullFields("m14StkPickListDet", vpConnStr, "VoucherNumber='" & GetDsValue(pDsHeader, "SoNumber") & "'")

                ' Close Connection 
                If (conn.State = ConnectionState.Open) Then
                    conn.Close()
                End If
            Else
                cls00Connection.UpdateData("DELETE FROM m14StkPickListDet WHERE Source='ARSO' And SourceSQLID=" & Val(GetDsValue(pDsDetail, "Code", i)))
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

#Region "DOCUMENT REVISION LOG"

    Public Sub m02So_InsertSoDetRevLog(ByVal pSoNumber As String, ByVal pSubCode As String, ByVal pRefType As String, ByVal pCostCode As String,
                                       ByVal pItemCode As String, ByVal pDescription As String, ByVal pCurrency As String, ByVal pQuantityOrder As Decimal,
                                       ByVal pUnitOriginal As Decimal, ByVal pPoSqlCode As Decimal, ByVal pPoNumber As String, ByVal pAction As String,
                                       ByVal pRefSqlCode As Decimal, ByVal pOrigRefType As String, ByVal pReplaceQuantity As Integer)
        Dim Revision As Integer = m02So_GetSoCurrentRev(pSoNumber)
        Dim SubRevision As Integer = m02So_GetSoMaxSubRevision(pSoNumber) + 1

        Dim initSqlCode As Integer = cls00Common.InitSqlCode("M02SoDET_REV", "SoNumber", "SubRevStaff", vpStaffId, vpConnStr)
        If DBSetNull2Zero("M02SoDET_REV", "Code", initSqlCode) = False Then MsgBox("SET NUMBERIC ERROR !")

        Dim conn As New SqlConnection(vpConnStr)

        Try
            Dim strSql As String = " UPDATE M02SoDET_REV SET " &
                                    " SoNumber =@SoNumber, " &
                                    " SubCode =@SubCode, " &
                                    " RefType =@RefType, " &
                                    " CostCode =@CostCode, " &
                                    " ItemCode =@ItemCode, " &
                                    " Description =@Description, " &
                                    " Currency =@Currency, " &
                                    " QuantityOrder =@QuantityOrder, " &
                                    " UnitOriginal =@UnitOriginal, " &
                                    " POSQLCode =@POSQLCode, " &
                                    " PONumber =@PONumber, " &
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
            dsFieldLength = pGetTableFields("M02SoDET_REV", vpConnStr)


            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            ' Add Parameters
            cmdSql.Parameters.Add(New SqlParameter("@SoNumber", SqlDbType.NVarChar)).Value = Strings.Left(pSoNumber, pGetFieldLength(dsFieldLength, "Description"))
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
            cmdSql.Parameters.Add(New SqlParameter("@POSQLCode", SqlDbType.NVarChar)).Value = pPoSqlCode
            cmdSql.Parameters.Add(New SqlParameter("@PONumber", SqlDbType.NVarChar)).Value = Strings.Left(pPoNumber, pGetFieldLength(dsFieldLength, "PONumber"))
            cmdSql.Parameters.Add(New SqlParameter("@Action", SqlDbType.NVarChar)).Value = Strings.Left(pAction, pGetFieldLength(dsFieldLength, "Action"))
            cmdSql.Parameters.Add(New SqlParameter("@RefSqlCode", SqlDbType.Decimal)).Value = pRefSqlCode
            cmdSql.Parameters.Add(New SqlParameter("@Revision", SqlDbType.Decimal)).Value = Revision
            cmdSql.Parameters.Add(New SqlParameter("@SubRevision", SqlDbType.Decimal)).Value = SubRevision
            cmdSql.Parameters.Add(New SqlParameter("@SubRevStaff", SqlDbType.NVarChar)).Value = Strings.Left(vpStaffId, pGetFieldLength(dsFieldLength, "Description"))
            cmdSql.Parameters.Add(New SqlParameter("@OrigRefType", SqlDbType.NVarChar)).Value = Strings.Left(pOrigRefType, pGetFieldLength(dsFieldLength, "OrigRefType"))
            cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal)).Value = initSqlCode

            ' Execute Query
            cmdSql.ExecuteNonQuery()
            Call cls00Common.pProcessNullFields("M02SoDET_REV", vpConnStr, "code=" & initSqlCode)
        Catch ex As Exception
            Throw ex
        Finally
            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        End Try
    End Sub

    Public Function m02So_GetSoMaxSubRevision(ByVal pSoNumber As String) As Integer
        m02So_GetSoMaxSubRevision = 0
        Try
            Dim dsSoRev As DataSet = cls00Connection.getDataSet("SELECT Max(SubRevision) As MaxSubRevision FROM M02SoDET_REV WHERE SoNumber='" & cls00Regional.String_Filter(pSoNumber) & "'")
            If RowCount(dsSoRev) > 0 Then
                m02So_GetSoMaxSubRevision = Val(GetDsValue(dsSoRev, "MaxSubRevision"))
            End If
            dsSoRev.Clear()
            dsSoRev.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function m02So_SoDetRevExists(ByVal pRefSqlCode As Integer) As Boolean
        m02So_SoDetRevExists = False
        Try
            Dim dsSoRev As DataSet = cls00Connection.getDataSet("SELECT * FROM M02SODET_REV WHERE RefSqlCode=" & pRefSqlCode)
            If RowCount(dsSoRev) > 0 Then
                m02So_SoDetRevExists = True
            End If
            dsSoRev.Clear()
            dsSoRev.Dispose()
        Catch ex As Exception
            MsgBox("<z02So.m02So_PoDetRevExists>" & ex.Message)
        End Try
    End Function

    Public Function m02So_GetSoCurrentRev(ByVal pSoNumber As String) As Integer
        m02So_GetSoCurrentRev = 0
        Try
            Dim dsSoRev As DataSet = cls00Connection.getDataSet("SELECT Max(Revision) As MaxRevision FROM M02So_REV WHERE SoNumber='" & cls00Regional.String_Filter(pSoNumber) & "'")
            If RowCount(dsSoRev) > 0 AndAlso Val(GetDsValue(dsSoRev, "MaxRevision")) > 0 Then
                m02So_GetSoCurrentRev = Val(GetDsValue(dsSoRev, "MaxRevision"))
            Else
                m02So_GenSoNextRev(pSoNumber)
                m02So_GetSoCurrentRev = 1
            End If
            dsSoRev.Clear()
            dsSoRev.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Sub m02So_GenSoNextRev(ByVal pSoNumber As String)
        Try
            Dim dsSoRev As DataSet = cls00Connection.getDataSet("SELECT Max(Revision) As MaxRevision FROM M02So_REV WHERE SoNumber='" & cls00Regional.String_Filter(pSoNumber) & "'")
            If RowCount(dsSoRev) > 0 Then
                cls00Connection.UpdateData("INSERT INTO M02So_REV(SoNumber, Revision, RevDate, RevStaff) Values('" & cls00Regional.String_Filter(pSoNumber) & "', " & (Val(GetDsValue(dsSoRev, "MaxRevision")) + 1) & ", GetDate(), '" & cls00Regional.String_Filter(vpStaffId) & "')")
            Else
                cls00Connection.UpdateData("INSERT INTO M02So_REV(SoNumber, Revision, RevDate, RevStaff) Values('" & cls00Regional.String_Filter(pSoNumber) & "', 1, GetDate(), '" & cls00Regional.String_Filter(vpStaffId) & "')")
            End If
            dsSoRev.Clear()
            dsSoRev.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

#End Region

#Region "SO_PO_STID"

    ''' <summary>
    ''' 
    ''' </summary>
    ''' <param name="condition">A for m02SODet, B for m02SoPoDet_STID</param>
    ''' <param name="isPreAssignVendorInfo">Is Include Quotation Vendor Info?</param>
    Public Sub BatchLinkSODetToSOPO_STID(ByVal condition As String, ByVal isPreAssignVendorInfo As Boolean)

        Dim strSqlBalanceQty As String = " (SELECT T.QuantityOrder-T.AllocatedQty As BalanceQty, Code FROM 
                    (SELECT IsNull((Select Sum(PoQty) FROM m02SoPoDet_STID WHERE SoDetCode = A.Code), 0) As AllocatedQty, QuantityOrder, A.Code 
                    FROM m02SoDet A LEFT JOIN m02SoPoDet_STID B On (A.SONumber=B.SONumber And A.Code=B.SoDetCode) 
                    WHERE SubCode ='STID' " & condition & " ) AS T) "

        Dim arrColumnInsert() As String = {"SoNumber", "StockID", "SoDetCode", "PoQty", "PoCurr", "PoUnitOriginal", "PoValueOriginal", "PoCustCode", "EntryStaff", "EntryDate", "LastAddEditStaff", "LastAddEditDate"}
        Dim arrColumnSelect() As String
        If isPreAssignVendorInfo Then
            arrColumnSelect = {"A.SoNumber", "A.RefType", "A.Code", "T.BalanceQty", "C.OrderCurr", "C.OrderOrigPrice", "T.BalanceQty * C.OrderOrigPrice", "C.VendorID",
                               "'" & cls00Regional.String_Filter(vpStaffId) & "'", "GETDATE()", "'" & cls00Regional.String_Filter(vpStaffId) & "'", "GETDATE()"}
        Else
            arrColumnSelect = {"A.SoNumber", "A.RefType", "A.Code", "T.BalanceQty", "''", "0", "0", "''",
                               "'" & cls00Regional.String_Filter(vpStaffId) & "'", "GETDATE()", "'" & cls00Regional.String_Filter(vpStaffId) & "'", "GETDATE()"}
        End If

        Dim strSql As String = "INSERT INTO m02SoPoDet_STID (" & String.Join(",", arrColumnInsert) & ") 
                    SELECT " & String.Join(",", arrColumnSelect) & "  FROM m02SODet A 
                    LEFT OUTER JOIN m02SoPoDet_STID B On (A.SONumber=B.SONumber And A.Code=B.SoDetCode) 
                    LEFT OUTER JOIN m02QuoteDet C ON (A.SrcDOc = C.sonumber AND A.RefType = C.RefType AND A.Subcode = C.Subcode) 
                    LEFT OUTER JOIN m02Quote D On (C.SoNumber = D.SoNumber) JOIN " & strSqlBalanceQty & " As T On (A.code = T.code) 
                    WHERE 1 = 1 " & condition & " AND T.BalanceQty > 0 "

        cls00Connection.UpdateData(strSql)
        cls00Common.pProcessNullFields("m02SoPoDet_STID", vpConnStr, " SoDetCode IN (SELECT A.code FROM m02SoDet A LEFT JOIN m02SoPoDet_STID B ON (A.SONumber=B.SONumber and A.Code=B.SoDetCode) WHERE 1 = 1 " & condition & ") ")

    End Sub

    Public Sub BatchMatchingQuotePreAssign(ByVal condition As String)

        Call BatchLinkSODetToSOPO_STID(condition, True)

    End Sub

    Public Function m02So_SoPoDetSTIDExists(ByVal pSoDetCode As Integer) As Boolean
        m02So_SoPoDetSTIDExists = False
        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT 1 FROM m02SoPoDet_STID WHERE SoDetCode=" & pSoDetCode)
        If RowCount(dsTmp) > 0 Then
            m02So_SoPoDetSTIDExists = True
        End If

        dsTmp.Clear()
        dsTmp.Dispose()
    End Function

    Public Function m02So_SoPoDetSTIDGetPoNumber(ByVal pSoDetCode As Integer) As String
        m02So_SoPoDetSTIDGetPoNumber = ""
        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT PoNumber FROM m02SoPoDet_STID WHERE SoDetCode=" & pSoDetCode & " And IsNull(PoNumber, '')<>'' ")
        If RowCount(dsTmp) > 0 Then
            m02So_SoPoDetSTIDGetPoNumber = GetDsValue(dsTmp, "PoNumber")
        End If

        dsTmp.Clear()
        dsTmp.Dispose()
    End Function

    Public Sub m02So_SyncStockInfoToPo(ByVal pSoDetCode As Integer, ByVal pStockID As String, ByVal pDescription As String)
        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m02SoPoDet_STID WHERE SoDetCode=" & pSoDetCode)

        If RowCount(dsTmp) > 0 Then
            Dim conn As New SqlConnection(vpConnStr)

            Try
                Dim strSql As String = " UPDATE m02PODet SET " &
                                            " RefType=@txtDRefType , " &
                                            " Description=@txtDDescription , " &
                                            " LedgerCode =@txtDLedgerCode, " &
                                            " LedgerName =@txtDLedgerName, " &
                                            " PartNo=@txtDPartNo, " &
                                            " SupplierPartNo=@txtDSupplierPartNo, " &
                                            " LastAddEdit=GetDate()," &
                                            " LastAddEditStaff=@txtLastAddEditStaff " &
                                            " WHERE Code =@Code "

                ' Establish Connection
                conn.Open()

                Dim dsFieldLength As New DataSet
                dsFieldLength = pGetTableFields("m02PODet", vpConnStr)

                ' Create SQL Command
                Dim cmdSql As SqlCommand = conn.CreateCommand()
                cmdSql.CommandText = strSql

                For i = 0 To RowCount(dsTmp) - 1
                    ' Add Parameters
                    cmdSql.Parameters.Add(New SqlParameter("@txtDRefType", SqlDbType.NVarChar)).Value = Strings.Left(cls00Regional.String_Filter(pStockID), pGetFieldLength(dsFieldLength, "RefType"))
                    cmdSql.Parameters.Add(New SqlParameter("@txtDDescription", SqlDbType.NVarChar)).Value = Strings.Left(cls00Regional.String_Filter(pDescription), pGetFieldLength(dsFieldLength, "Description"))
                    cmdSql.Parameters.Add(New SqlParameter("@txtDLedgerCode", SqlDbType.NVarChar)).Value = Strings.Left(cls02Accounts.pDefLedgerComAccStock("STID", "PURO", GetDsValue(dsTmp, "PoCustCode", i), pStockID, "Cgldgr"), pGetFieldLength(dsFieldLength, "LedgerCode"))
                    cmdSql.Parameters.Add(New SqlParameter("@txtDLedgerName", SqlDbType.NVarChar)).Value = Strings.Left(cls02COA.COA_LedgerName(cls14Stock.m14Stock_StLdgr(pStockID), ""), pGetFieldLength(dsFieldLength, "LedgerName"))
                    cmdSql.Parameters.Add(New SqlParameter("@txtDPartNo", SqlDbType.NVarChar)).Value = Strings.Left(cls00Regional.String_Filter(cls14Stock.m14Stock_PartNo(pStockID)), pGetFieldLength(dsFieldLength, "PartNo"))
                    cmdSql.Parameters.Add(New SqlParameter("@txtDSupplierPartNo", SqlDbType.NVarChar)).Value = Strings.Left(cls00Regional.String_Filter(cls14Stock.m14DefContactPartNo(pStockID, GetDsValue(dsTmp, "PoCustCode", i))), pGetFieldLength(dsFieldLength, "SupplierPartNo"))

                    cmdSql.Parameters.Add(New SqlParameter("@txtLastAddEditStaff", SqlDbType.NVarChar)).Value = Strings.Left(cls00Regional.String_Filter(vpStaffId), pGetFieldLength(dsFieldLength, "LastAddEditStaff"))
                    cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal)).Value = Val(GetDsValue(dsTmp, "PoDetCode", i))
                    ' Execute Query
                    cmdSql.ExecuteNonQuery()
                Next
                dsFieldLength.Clear()
                dsFieldLength.Dispose()

            Catch ex As Exception
                MsgBox("<z02So.m02So_SyncStockInfo> " & ex.Message)
            Finally
                ' Close Connection
                If (conn.State = ConnectionState.Open) Then
                    conn.Close()
                End If
            End Try

            cls00Connection.UpdateData("UPDATE m02SoPoDet_STID SET StockID='" & cls00Regional.String_Filter(pStockID) & "' WHERE SoDetCode=" & pSoDetCode)
        End If

        dsTmp.Clear()
        dsTmp.Dispose()
    End Sub

    Public Function m02So_pCheckAllocatedQuantity(ByVal pSoPo_STIDCode As Integer, ByVal pSoDetCode As Integer, ByVal pPoQty As Decimal, Optional ByRef pBalanceQty As Decimal = 0) As Boolean
        m02So_pCheckAllocatedQuantity = False
        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT T.QuantityOrder-T.AllocatedQty As BalanceQty FROM " &
                    " (SELECT IsNull((Select Sum(PoQty) FROM m02SoPoDet_STID WHERE SoDetCode=m02SoDet.Code And IsNull(PoDetCode, 0)=0 And Code<>" & pSoPo_STIDCode & "), 0)+" &
                    " IsNull((Select Sum(B.QuantityOrder) FROM m02SoPoDet_STID A Inner Join m02PoDet B On A.PoDetCode=B.Code WHERE A.SoDetCode=m02SoDet.Code And A.Code<>" & pSoPo_STIDCode & "), 0) As AllocatedQty, " &
                    " * FROM m02SoDet " &
                " WHERE Code=" & pSoDetCode & ") As T", vpConnStr)

        If RowCount(dsTmp) > 0 Then
            If Val(GetDsValue(dsTmp, "BalanceQty")) - pPoQty >= 0 Then
                m02So_pCheckAllocatedQuantity = True
            Else
                pBalanceQty = Val(GetDsValue(dsTmp, "BalanceQty"))
            End If
        End If

        dsTmp.Clear()
        dsTmp.Dispose()
    End Function

    Public Function m02So_ItemReplacement(ByVal pCode As Decimal, ByVal pNewStockID As String, ByVal pNewPartNo As String,
                                          ByVal pNewDescription As String, ByVal pReplaceQuantity As Decimal, ByVal pLink As String,
                                          Optional pOldPoDetCode As Decimal = 0,
                                          Optional pNewPoDetCode As Decimal = 0, Optional pNewSupplierConfirmDetCode As Decimal = 0) As Boolean

        m02So_ItemReplacement = False
        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m02SoDet WHERE CODE=" & pCode)
        If vpMod0732 And vppSoDocumentRevLog And vppItemReplacementLog Then
            cls02So.m02So_GenSoNextRev(GetDsValue(dsTmp, "SoNumber"))
        End If

        If RowCount(dsTmp) > 0 Then
            Dim ds02So As DataSet = cls00Connection.getDataSet("SELECT * FROM m02So WHERE SoNumber='" & cls00Regional.String_Filter(GetDsValue(dsTmp, "SoNumber")) & "'")
            If GetDsValue(ds02So, "PostStatus") = "P" Then Call Global.Z02SO.m02SO_Update_Reverse_SO(ds02So, dsTmp, "R", False)

            Dim dsFieldLength As DataSet = pGetTableFields("m02PoDet", vpConnStr)

            Dim NewStockID As String = Strings.Left(pNewStockID, pGetFieldLength(dsFieldLength, "RefType"))
            Dim NewPartNo As String = Strings.Left(pNewStockID, pGetFieldLength(dsFieldLength, "ItemCode"))
            Dim NewDescription As String = Strings.Left(pNewDescription, pGetFieldLength(dsFieldLength, "Description"))

            Dim NewSoCode As Decimal = 0

            If pReplaceQuantity = Val(GetDsValue(dsTmp, "QuantityOrder")) Then
                NewSoCode = pCode
                Dim oriregtype As String = ""
                If vppRemainOriginalQuoteStockID Then
                    oriregtype = GetDsValue(dsTmp, "OrigRefType")
                    If oriregtype = "" Then
                        oriregtype = ",OrigRefType=N'" & cls00Regional.String_Filter(GetDsValue(dsTmp, "RefType")) & "' "
                    Else
                        oriregtype = ""
                    End If
                Else
                    oriregtype = ",OrigRefType=N'" & cls00Regional.String_Filter(GetDsValue(dsTmp, "RefType")) & "' "
                End If

                cls00Connection.UpdateData("UPDATE m02SoDet SET RefType=N'" & cls00Regional.String_Filter(NewStockID) & "', " &
                                           "ItemCode=N'" & cls00Regional.String_Filter(NewPartNo) & "', " &
                                           "Description=N'" & cls00Regional.String_Filter(NewDescription) & "'" &
                                          oriregtype &
                                           "WHERE CODE=" & pCode)

                If GetDsValue(ds02So, "PostStatus") = "P" Then Call Global.Z02SO.m02SO_Update_Reverse_SO(ds02So, dsTmp, "U", False)

                Dim ds02SoPoDet As DataSet = cls00Connection.getDataSet("SELECT * FROM m02SoPoDet_STID WHERE SoDetCode=" & pCode & " And PoDetCode=" & pOldPoDetCode)
                If RowCount(ds02SoPoDet) > 0 Then
                    Dim strSql As String = ""
                    strSql = "UPDATE m02SoPoDet_STID SET " &
                                " StockID=N'" & cls00Regional.String_Filter(NewStockID) & "' , " &
                                " LastAddEditStaff=N'" & cls00Regional.String_Filter(vpStaffId) & "'," &
                                " LastAddEditDate=GetDate() " &
                                " WHERE CODE = " & GetDsValue(ds02SoPoDet, "Code")
                    cls00Connection.UpdateData(strSql)
                End If
                ds02SoPoDet.Clear()
                ds02SoPoDet.Dispose()
            Else
                NewSoCode = cls00Common.InitSqlCode("m02SODet", "SONumber", "EntryStaff", vpStaffId, vpConnStr)

                Dim Sequence As String = Global.Z02SO.m02So_GetNextSequence(GetDsValue(dsTmp, "SoNumber"))

                Dim Ratio As Decimal = pReplaceQuantity / Val(GetDsValue(dsTmp, "QuantityOrder"))
                Dim QuantityOrder As Decimal = pReplaceQuantity
                Dim QuantityIn As Decimal = Val(GetDsValue(dsTmp, "QuantityIn")) * Ratio
                Dim QuantityBill As Decimal = Val(GetDsValue(dsTmp, "QuantityBill")) * Ratio
                Dim ValueOriginal As Decimal = Val(GetDsValue(dsTmp, "ValueOriginal")) * Ratio
                Dim AppliedBill As Decimal = Val(GetDsValue(dsTmp, "AppliedBill")) * Ratio
                Dim OrderQty As Decimal = Val(GetDsValue(dsTmp, "OrderQty")) * Ratio
                Dim OrderOrigValue As Decimal = Val(GetDsValue(dsTmp, "OrderOrigValue")) * Ratio
                Dim CutOffQtyBill As Decimal = Val(GetDsValue(dsTmp, "CutOffQtyBill")) * Ratio
                Dim ShipQty As Decimal = Val(GetDsValue(dsTmp, "ShipQty")) * Ratio
                Dim NoOfCarton As Decimal = Val(GetDsValue(dsTmp, "NoOfCarton")) * Ratio
                Dim IncommingQty As Decimal = Val(GetDsValue(dsTmp, "IncommingQty")) * Ratio
                Dim PackQty As Decimal = Val(GetDsValue(dsTmp, "PackQty")) * Ratio
                Dim NoDel As Decimal = Val(GetDsValue(dsTmp, "NoDel")) * Ratio

                Dim strSql As String = ""
                strSql = "UPDATE m02SoDet SET " &
                                "QuantityOrder=" & Val(GetDsValue(dsTmp, "QuantityOrder")) - QuantityOrder & ", " &
                                "QuantityIn=" & Val(GetDsValue(dsTmp, "QuantityIn")) - QuantityIn & ", " &
                                "QuantityBill=" & Val(GetDsValue(dsTmp, "QuantityBill")) - QuantityBill & ", " &
                                "ValueOriginal=" & Val(GetDsValue(dsTmp, "ValueOriginal")) - ValueOriginal & ", " &
                                "AppliedBill=" & Val(GetDsValue(dsTmp, "AppliedBill")) - AppliedBill & ", " &
                                "LastAddEditStaff=N'" & cls00Regional.String_Filter(vpStaffId) & "', " &
                                "LastAddEditDate=GetDate(), " &
                                "NoDel=" & Val(GetDsValue(dsTmp, "NoDel")) - NoDel & ", " &
                                "OrderQty=" & Val(GetDsValue(dsTmp, "OrderQty")) - OrderQty & ", " &
                                "OrderOrigValue=" & Val(GetDsValue(dsTmp, "OrderOrigValue")) - OrderOrigValue & ", " &
                                "NoOfCarton=" & Val(GetDsValue(dsTmp, "NoOfCarton")) - NoOfCarton & ", " &
                                "CutOffQtyBill=" & Val(GetDsValue(dsTmp, "CutOffQtyBill")) - CutOffQtyBill & ", " &
                                "ShipQty=" & Val(GetDsValue(dsTmp, "ShipQty")) - ShipQty & ", " &
                                "WebFlowFrom='ZS', " &
                                "WebFlowTo='ZS', " &
                                "WebEditSource='ZS', " &
                                "FlowFrom='ZS', " &
                                "FlowTo='ZS', " &
                                "EditSource='ZS', " &
                                "IncommingQty=" & Val(GetDsValue(dsTmp, "IncommingQty")) - IncommingQty & ", " &
                                "PackQty=" & Val(GetDsValue(dsTmp, "PackQty")) - PackQty & " " &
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


                strSql = "UPDATE m02SoDet SET " &
                                    "SoNumber=Old.SoNumber, " &
                                    "SubCode=Old.SubCode, " &
                                    "MainRefCode=Old.MainRefCode, " &
                                    "RefType=N'" & cls00Regional.String_Filter(NewStockID) & "', " &
                                    "BillStatus=Old.BillStatus, " &
                                    "DeliverStatus=Old.DeliverStatus, " &
                                    "CostCode=Old.CostCode, " &
                                    "ItemCode=N'" & cls00Regional.String_Filter(NewPartNo) & "', " &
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
                                    "EntryStaff=N'" & cls00Regional.String_Filter(vpStaffId) & "', " &
                                    "EntryDate=GetDate(), " &
                                    "LastAddEditStaff=N'" & cls00Regional.String_Filter(vpStaffId) & "', " &
                                    "LastAddEditDate=GetDate(), " &
                                    "KSt=Old.KSt, " &
                                    "MenuGroupID=Old.MenuGroupID, " &
                                    "MenuGroupName=Old.MenuGroupName, " &
                                    "MenuItemID=Old.MenuItemID, " &
                                    "MenuItemDesc=Old.MenuItemDesc, " &
                                    "FoodItemDesc=Old.FoodItemDesc, " &
                                    "SubLedgerCode=Old.SubLedgerCode, " &
                                    "SourceSQLID=Old.SourceSQLID, " &
                                    "POSQLCode=" & pNewPoDetCode & ", " &
                                    "PONumber=Old.PONumber, " &
                                    "MenuOrderID=Old.MenuOrderID, " &
                                    "EventDescrip1=Old.EventDescrip1, " &
                                    "NoDel=" & NoDel & ", " &
                                    "EventDate=Old.EventDate, " &
                                    "EventTime=Old.EventTime, " &
                                    "VendorID=Old.VendorID, " &
                                    "OrderQty=" & OrderQty & ", " &
                                    "OrderUnitMs=Old.OrderUnitMs, " &
                                    "OrderCurr=Old.OrderCurr, " &
                                    "OrderOrigPrice=Old.OrderOrigPrice, " &
                                    "OrderDiscP=Old.OrderDiscP, " &
                                    "OrderOrigValue=" & OrderOrigValue & ", " &
                                    "OrderEditStaff=Old.OrderEditStaff, " &
                                    "OrderEditDate=Old.OrderEditDate, " &
                                    "NoOfCarton=" & NoOfCarton & ", " &
                                    "WebCode=Old.WebCode, " &
                                    "PhaseNo=Old.PhaseNo, " &
                                    "CutOffQtyBill=" & CutOffQtyBill & ", " &
                                    "ShipQty=" & ShipQty & ", " &
                                    "DeliveryDate=Old.DeliveryDate, " &
                                    "DeliveryTime=Old.DeliveryTime, " &
                                    "CollectionDate=Old.CollectionDate, " &
                                    "CollectionTime=Old.CollectionTime, " &
                                    "EC=Old.EC, " &
                                    "ClientTasteInstr=Old.ClientTasteInstr, " &
                                    "SpecialPrice=Old.SpecialPrice, " &
                                    "JobOrder=Old.JobOrder, " &
                                    "WebCreateDeviceID=Old.WebCreateDeviceID, " &
                                    "WebCreateSource=Old.WebCreateSource, " &
                                    "WebFlowFrom=Old.WebFlowFrom, " &
                                    "WebFlowTo=Old.WebFlowTo, " &
                                    "WebEditSource=Old.WebEditSource, " &
                                    "WebDeleteStatus=Old.WebDeleteStatus, " &
                                    "WebLastEditDevice=Old.WebLastEditDevice, " &
                                    "Alacarte=Old.Alacarte, " &
                                    "AddOn=Old.AddOn, " &
                                    "DSt=Old.DSt, " &
                                    "PSt=Old.PSt, " &
                                    "PackedDate=Old.PackedDate, " &
                                    "SchPackDate=Old.SchPackDate, " &
                                    "SchPackTime=Old.SchPackTime, " &
                                    "CreateDeviceID=Old.CreateDeviceID, " &
                                    "CreateSource=Old.CreateSource, " &
                                    "FlowFrom=Old.FlowFrom, " &
                                    "FlowTo=Old.FlowTo, " &
                                    "EditSource=Old.EditSource, " &
                                    "DeleteStatus=Old.DeleteStatus, " &
                                    "LastEditDevice=Old.LastEditDevice, " &
                                    "SlotName=Old.SlotName, " &
                                    "RefMealContract=Old.RefMealContract, " &
                                    "RefMealContractRev=Old.RefMealContractRev, " &
                                    "Origin=Old.Origin, " &
                                    "Brand=Old.Brand, " &
                                    "OrderType=Old.OrderType, " &
                                    "BrandDesc=Old.BrandDesc, " &
                                    "SrcDOc=Old.SrcDOc, " &
                                    "SrcSQLCode=Old.SrcSQLCode, " &
                                    "SrcModule=Old.SrcModule, " &
                                    "UnitWeight=Old.UnitWeight, " &
                                    "IncommingQty=" & IncommingQty & ", " &
                                    "PackQty=" & PackQty & " " &
                                   oriregtype &
                                    "FROM (SELECT * FROM m02SoDet WHERE CODE=" & pCode & ") Old " &
                                    "WHERE m02SoDet.Code=" & NewSoCode

                cls00Connection.UpdateData(strSql)

                Dim dsUpdate As DataSet = cls00Connection.getDataSet("SELECT * FROM m02SoDet WHERE CODE IN (" & pCode & "," & NewSoCode & ")")
                If GetDsValue(ds02So, "PostStatus") = "P" Then Call Global.Z02SO.m02SO_Update_Reverse_SO(ds02So, dsUpdate, "U", 0)
                If GetDsValue(ds02So, "PostStatus") = "P" Then Call Global.Z02SO.m02SO_Update_Reverse_SO(ds02So, dsUpdate, "U", 1)
                dsUpdate.Clear()
                dsUpdate.Dispose()

                If pNewPoDetCode = 0 Then
                    cls00Connection.UpdateData("DELETE FROM m02SoPoDet_STID WHERE SoDetCode=" & pCode)
                Else
                    Dim ds02SoPoDet As DataSet = cls00Connection.getDataSet("SELECT * FROM m02SoPoDet_STID WHERE SoDetCode=" & pCode & " And PoDetCode=" & pOldPoDetCode)
                    If RowCount(ds02SoPoDet) > 0 Then
                        Dim ds02Po As DataSet = cls00Connection.getDataSet("SELECT * FROM m02PoDet WHERE CODE=" & pNewPoDetCode)
                        If RowCount(ds02Po) > 0 Then
                            Dim pSoPoDetCode As Decimal = cls00Common.InitSqlCode("m02SoPoDet_STID", "PoNumber", "EntryStaff", vpStaffId, vpConnStr)

                            strSql = "UPDATE m02SoPoDet_STID SET " &
                                        " PoNumber=N'" & cls00Regional.String_Filter(GetDsValue(ds02SoPoDet, "PoNumber")) & "'," &
                                        " SoNumber=N'" & cls00Regional.String_Filter(GetDsValue(ds02SoPoDet, "SoNumber")) & "'," &
                                        " StockID=N'" & cls00Regional.String_Filter(NewStockID) & "' , " &
                                        " SoDetCode=" & NewSoCode & " , " &
                                        " PoDetCode=" & pNewPoDetCode & " , " &
                                        " PoQty=" & Val(GetDsValue(ds02Po, "QuantityOrder")) & " , " &
                                        " PoCurr=N'" & cls00Regional.String_Filter(GetDsValue(ds02SoPoDet, "PoCurr")) & "' , " &
                                        " PoDiscP=" & Val(GetDsValue(ds02SoPoDet, "PoDiscP")) & " , " &
                                        " PoUnitOriginal=" & Val(GetDsValue(ds02Po, "UnitOriginal")) & " , " &
                                        " PoValueOriginal=" & Val(GetDsValue(ds02Po, "ValueOriginal")) & " , " &
                                        " PoCustCode=N'" & cls00Regional.String_Filter(GetDsValue(ds02SoPoDet, "PoCustCode")) & "' , " &
                                        " EntryStaff=N'" & cls00Regional.String_Filter(vpStaffId) & "' , " &
                                        " EntryDate=GetDate() , " &
                                        " LastAddEditStaff=N'" & cls00Regional.String_Filter(vpStaffId) & "'," &
                                        " LastAddEditDate=GetDate() " &
                                        " WHERE CODE = " & pSoPoDetCode
                            cls00Connection.UpdateData(strSql)
                        End If

                        ds02Po.Clear()
                        ds02Po.Dispose()

                        cls00Connection.UpdateData("UPDATE m02SoPoDet_STID SET PoQty=" & Val(GetDsValue(ds02SoPoDet, "PoQty")) - Val(GetDsValue(ds02Po, "QuantityOrder")) & ", PoValueOriginal=" & Val(GetDsValue(ds02SoPoDet, "PoQty")) - Val(GetDsValue(ds02Po, "ValueOriginal")) & " WHERE CODE=" & Val(GetDsValue(ds02SoPoDet, "CODE")))
                    End If

                    ds02SoPoDet.Clear()
                    ds02SoPoDet.Dispose()

                    cls00Connection.UpdateData("UPDATE m02PoDet SET RefSQLCode=" & NewSoCode & " WHERE CODE=" & pNewPoDetCode)
                    cls00Connection.UpdateData("UPDATE m14SupplierConfirmDet SET SOSQLCode=" & NewSoCode & " WHERE CODE=" & pNewSupplierConfirmDetCode)
                End If
            End If

            If vppItemReplacementLog Then
                Call Global.Z02SO.pInsertSoRevLog("REPLACEADD", NewSoCode, pReplaceQuantity)
                Call Global.Z02SO.pInsertSoRevLog("UPDATE ADD", pCode, pReplaceQuantity)
            End If

            If pLink = "PO" Or pLink = "SO" Or pLink = "SC" Then
                Call cls02Accounts.m02Quote_ItemReplacement(Val(GetDsValue(dsTmp, "SrcSQLCode")), pNewStockID, pNewPartNo, pNewDescription, pReplaceQuantity, pLink)
            End If
            dsFieldLength.Clear()
            dsFieldLength.Dispose()

            ds02So.Clear()
            ds02So.Dispose()
        End If

        dsTmp.Clear()
        dsTmp.Dispose()

        m02So_ItemReplacement = True

    End Function

    Public Function IndentGeneratePO(ByVal lsSOCode As String, ByRef lsGeneratedPO As List(Of String)) As Boolean
        IndentGeneratePO = False

        Dim lsGenPOInvalidVendor As New List(Of String)
        Dim lsGenPOFailVendor As New List(Of String)
        lsGeneratedPO = New List(Of String)

        Try
            Dim dsFieldLength As New DataSet
            dsFieldLength = pGetTableFields("m02po", vpConnStr)

            Using dsInvalidVendor As DataSet = cls00Connection.getDataSet("
                SELECT DISTINCT PoCustCode FROM m02SoPoDet_STID A 
                LEFT OUTER JOIN m03ContactMaster B ON A.POCustCode=B.ContID
                WHERE A.Code IN (" & lsSOCode & ") AND B.CODE IS NULL AND IsNull(A.PoNumber, '')=''")

                For i = 0 To RowCount(dsInvalidVendor) - 1
                    lsGenPOInvalidVendor.Add(GetDsValue(dsInvalidVendor, "VendorID", i))
                Next
            End Using

            Using dsPO As DataSet = cls00Connection.getDataSet("
                SELECT A.PoCustCode As VendorID, B.ContType, B.ContName
                FROM m02SoPoDet_STID A
                INNER JOIN m03ContactMaster B ON A.POCustCode=B.ContID
                WHERE A.Code IN (" & lsSOCode & ") AND IsNull(A.PoNumber, '')='' 
                Group By A.PoCustCode, B.ContType, B.ContName")
                For i = 0 To RowCount(dsPO) - 1
                    Try
                        Dim ShippingTerm As String = ""
                        Dim intSqlCode As Decimal = cls02Po.InitSqlCode("m02PO", "PoNumber", "StaffId", vpStaffId, vpConnStr)
                        Dim PoNumber As String = ""

                        Dim Period As String = Format(Now, "yyyyMM")


                        Dim ContactType As String = GetDsValue(dsPO, "ContType", i)
                        Dim CustCode As String = GetDsValue(dsPO, "VendorID", i)
                        Dim CustName As String = GetDsValue(dsPO, "ContName", i)

                        If ContactType.ToUpper = "COMPANY" Then
                            Using ds03Company As DataSet = cls00Connection.getDataSet("
                                SELECT Code, POPrefix, PONumber, ShippingTerm FROM m03Company WHERE ID='" & cls00Regional.String_Filter(CustCode) & "'")

                                ShippingTerm = Strings.Left(GetDsValue(ds03Company, "ShippingTerm"), pGetFieldLength(dsFieldLength, "ShippingTerm"))

                                If UCase(vppCompanyPONumber) = "SUPPLIER" Then
                                    If RowCount(ds03Company) > 0 Then
                                        If Trim(GetDsValue(ds03Company, "POPrefix")) = "" Then
                                            MsgBox("Company " & CustCode & " Prefix is empty! Please Setup Company Information. ")
                                            Exit Function
                                        End If

                                        PoNumber = cls02Po.DocControlByCompany(GetDsValue(ds03Company, "POPrefix"), vppDocWidthPuro, Format(Now, "yyyyMM"), Val(GetDsValue(ds03Company, "PONumber")), Val(GetDsValue(ds03Company, "Code")))
                                    Else
                                        MsgBox("Company " & CustCode & " is not exists!")
                                        Exit Function

                                    End If
                                End If
                            End Using
                        End If

                        If PoNumber.Equals(String.Empty) Then
                            PoNumber = cls00DocControl.DocControl_Add("PO", vppDocWidthPuro, Format(Now, "yyyyMM"))
                        End If

                        Dim dsComP As New DataSet
                        Select Case ContactType
                            Case "COMPANY", ""
                                dsComP = cls00Connection.getDataSet("select * from m03company where id='" & CustCode & "'")
                            Case "PERSON"
                                dsComP = cls00Connection.getDataSet("select * from M03PERSON where id='" & CustCode & "'")
                        End Select
                        Dim entryStaff As String = Strings.Left(cls00Regional.String_Filter(vpStaffId), pGetFieldLength(dsFieldLength, "STAFFID"))

                        Dim currPeriod As String = "Period" & Now.Month.ToString("00")

                        Select Case ContactType
                            Case "COMPANY"

                                Dim SqlHeader As String = "Update m02po set PoNumber ='" & PoNumber & "' ,ShippingTerm=N'" & cls00Regional.String_Filter(ShippingTerm) & "', PoDate = getdate(), DocType = 'PURO', PostStatus = 'O', BillStatus = 'O', GlStatus = 'O', DeliverStatus = 'O', CloseStatus = 'O', DocPrefix = 'PO', InChargeCode = '" & cls00Regional.String_Filter(vpStaffId) & "', PrepareByCode = '" & cls00Regional.String_Filter(vpStaffId) & "' " &
                                                            ",Currency = '', ExchangeRate = 1 , ContactType = '" & cls00Regional.String_Filter(ContactType) & "' " &
                                                            ",CustCode = '" & cls00Regional.String_Filter(CustCode) & "', CustName = '" & cls00Regional.String_Filter(CustName) & "', CustAttention='" & cls00Regional.String_Filter(GetDsValue(dsComP, "ContactPerson")) & "',GST = '', CalendarPeriod = '" & Period & "', GlPeriod = '" & Period & "', NumberItem = 0,TotalQuantity=0 " &
                                                            ",CustAddress1 = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(dsComP, "Address1"), pGetFieldLength(dsFieldLength, "CustAddress1"))) & "',CustFax = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(dsComP, "Fax"), pGetFieldLength(dsFieldLength, "CustFax"))) & "',Terms = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(dsComP, "ArTerm"), pGetFieldLength(dsFieldLength, "Terms"))) & "' " &
                                                            ", CustAddBlock = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(dsComP, "AddBlock"), pGetFieldLength(dsFieldLength, "CustAddBlock"))) & "', CustAddNos = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(dsComP, "AddNos"), pGetFieldLength(dsFieldLength, "CustAddNos"))) & "', CustAddFloor = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(dsComP, "AddFloor"), pGetFieldLength(dsFieldLength, "CustAddFloor"))) & "', CustAddUnit = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(dsComP, "AddUnit"), pGetFieldLength(dsFieldLength, "CustAddUnit"))) & "' " &
                                                            ", CustAddBuilding = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(dsComP, "AddBuilding"), pGetFieldLength(dsFieldLength, "CustAddBuilding"))) & "', CustAddStreet = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(dsComP, "AddStreet"), pGetFieldLength(dsFieldLength, "CustAddStreet"))) & "', CustAddPostal = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(dsComP, "AddPostal"), pGetFieldLength(dsFieldLength, "CustAddPostal"))) & "', CustAddState = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(dsComP, "AddState"), pGetFieldLength(dsFieldLength, "CustAddState"))) & "' " &
                                                            ", CustAddCity = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(dsComP, "AddCity"), pGetFieldLength(dsFieldLength, "CustAddCity"))) & "', CustAddCountry = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(dsComP, "AddCountry"), pGetFieldLength(dsFieldLength, "CustAddCountry"))) & "', CustTelephone = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(dsComP, "Telephone"), pGetFieldLength(dsFieldLength, "CustTelephone"))) & "' " &
                                                            ",STAFFID=N'" & entryStaff & "',EntryDate=GETDATE(),LastAddEditStaff=N'" & entryStaff & "',LastAddEdit=GETDATE() where Code = " & intSqlCode
                                cls00Connection.UpdateData(SqlHeader)
                            Case "PERSON"

                                Dim SqlHeader As String = "Update m02po set PoNumber ='" & PoNumber & "' ,ShippingTerm=N'" & cls00Regional.String_Filter(ShippingTerm) & "', PoDate = getdate(), DocType = 'PURO', PostStatus = 'O', BillStatus = 'O', GlStatus = 'O', DeliverStatus = 'O', CloseStatus = 'O', DocPrefix = 'PO', InChargeCode = '" & cls00Regional.String_Filter(vpStaffId) & "', PrepareByCode = '" & cls00Regional.String_Filter(vpStaffId) & "' " &
                                                            ",Currency = '', ExchangeRate = 1 , ContactType = '" & cls00Regional.String_Filter(ContactType) & "' " &
                                                            ",CustCode = '" & cls00Regional.String_Filter(CustCode) & "', CustName = '" & cls00Regional.String_Filter(CustName) & "', GST = '', CalendarPeriod = '" & Period & "', GlPeriod = '" & Period & "', NumberItem = 0,TotalQuantity=0 " &
                                                            ",CustAddress1 = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(dsComP, "Address1"), pGetFieldLength(dsFieldLength, "CustAddress1"))) & "',CustFax = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(dsComP, "TelFax"), pGetFieldLength(dsFieldLength, "CustFax"))) & "' " &
                                                            ", CustAddBlock = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(dsComP, "AddBlock"), pGetFieldLength(dsFieldLength, "CustAddBlock"))) & "', CustAddNos = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(dsComP, "AddNos"), pGetFieldLength(dsFieldLength, "CustAddNos"))) & "', CustAddFloor = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(dsComP, "AddFloor"), pGetFieldLength(dsFieldLength, "CustAddFloor"))) & "', CustAddUnit = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(dsComP, "AddUnit"), pGetFieldLength(dsFieldLength, "CustAddUnit"))) & "' " &
                                                            ", CustAddBuilding = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(dsComP, "ADDBUILDING"), pGetFieldLength(dsFieldLength, "CustAddBuilding"))) & "', CustAddStreet = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(dsComP, "ADDSTREET"), pGetFieldLength(dsFieldLength, "CustAddStreet"))) & "', CustAddPostal = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(dsComP, "ADDPOSTAL"), pGetFieldLength(dsFieldLength, "CustAddPostal"))) & "', CustAddState = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(dsComP, "AddState"), pGetFieldLength(dsFieldLength, "CustAddState"))) & "' " &
                                                            ", CustAddCity = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(dsComP, "ADDCITY"), pGetFieldLength(dsFieldLength, "CustAddCity"))) & "', CustAddCountry = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(dsComP, "ADDCOUNTRY"), pGetFieldLength(dsFieldLength, "CustAddCountry"))) & "', CustTelephone = '" & cls00Regional.String_Filter(Strings.Left(GetDsValue(dsComP, "TelMobile"), pGetFieldLength(dsFieldLength, "CustTelephone"))) & "' " &
                                                            ",STAFFID=N'" & entryStaff & "',EntryDate=GETDATE(),LastAddEditStaff=N'" & entryStaff & "',LastAddEdit=GETDATE() where Code = " & intSqlCode
                                cls00Connection.UpdateData(SqlHeader)
                        End Select

                        'Insert PO Detail

                        Dim strSql As String = "SELECT POCustCode, StockID, POCurr, 
                                                    SUM(POValueOriginal)/SUM(POQty) AS UnitOriginal, SUM(POQty) AS QuantityOrder, 
                                                    SUM(POValueOriginal) AS ValueOriginal 
                                                FROM m02SOPODet_STID 
                                                WHERE POCustCode='" & cls00Regional.String_Filter(GetDsValue(dsPO, "VenDorID", i)) & "' 
                                                AND Code IN (" & lsSOCode & ") AND IsNull(PoNumber, '')=''
                                                GROUP BY POCustCode, StockID, POCurr"

                        Dim dsDet As DataSet = cls00Connection.getDataSet(strSql)

                        Dim dt As New DataTable
                        Call generatePOCol(dt)

                        If RowCount(dsDet) > 0 Then
                            For n = 0 To RowCount(dsDet) - 1
                                Dim ledgerCode = cls02Accounts.pDefLedgerComAccStock("STID", "PURO", GetDsValue(dsDet, "PoCustCode", n), GetDsValue(dsDet, "StockID", n), "Cgldgr")
                                Dim LedgerName = cls02COA.COA_LedgerName(cls14Stock.m14Stock_StLdgr(GetDsValue(dsDet, "StockID", n)), "")
                                Dim partNo = cls00Regional.String_Filter(cls14Stock.m14Stock_PartNo(GetDsValue(dsDet, "StockID", n)))
                                Dim SuppPartNo = cls00Regional.String_Filter(cls14Stock.m14DefContactPartNo(GetDsValue(dsDet, "StockID", n), CustCode))

                                Dim dr = dt.NewRow
                                dr("PoNumber") = PoNumber
                                dr("SubCode") = "STID"
                                dr("Sequence") = ""
                                dr("MainRefCode") = ""
                                dr("RefType") = GetDsValue(dsDet, "StockID", n)
                                dr("BillStatus") = "O"
                                dr("DeliverStatus") = "O"
                                dr("CostCode") = cls00Regional.String_Filter(vppZstockDefWhBranch)
                                dr("ItemCode") = cls00Regional.String_Filter(vppZstockDefLoca)
                                dr("DetailCode") = 0
                                dr("Description") = cls14Stock.m14Stock_Descrip1(GetDsValue(dsDet, "StockID", n))
                                dr("Currency") = GetDsValue(dsDet, "POCurr", n)
                                dr("QuantityOrder") = Val(GetDsValue(dsDet, "QuantityOrder", n))
                                dr("QuantityIN") = 0
                                dr("QuantityBill") = 0
                                dr("UnitMs") = ""
                                dr("UnitOriginal") = Val(GetDsValue(dsDet, "UnitOriginal", n))
                                dr("DiscP") = Math.Round((1 - Val(GetDsValue(dsDet, "ValueOriginal", n)) / (Val(GetDsValue(dsDet, "QuantityOrder", n)) * Val(GetDsValue(dsDet, "UnitOriginal", n)))) * 100, 4)
                                dr("ValueOriginal") = Val(GetDsValue(dsDet, "ValueOriginal", n))
                                dr("AppliedBill") = 0
                                dr("LedgerCode") = ledgerCode
                                dr("LedgerName") = LedgerName
                                dr("Comments") = ""
                                dr("PartNo") = partNo
                                dr("SupplierPartNo") = SuppPartNo
                                dr("ProspectID") = ""
                                dr("JobOrder") = ""
                                dr("SubType") = ""
                                dr("RefSQLCode") = 0
                                dr("RefDocNo") = ""
                                dr("SpecialPrice") = False
                                dr("EntryDate") = Now
                                dr("staffid") = vpStaffId
                                dr("LastAddEdit") = Now
                                dr("LastAddEditStaff") = vpStaffId
                                dt.Rows.Add(dr)
                            Next

                            Using sqlcon As New SqlConnection(vpConnStr)
                                sqlcon.Open()
                                Using bulkcopy As New SqlBulkCopy(sqlcon)
                                    bulkcopy.DestinationTableName = "dbo.m02PODet"
                                    Using dsDBColName = cls00Connection.getDataSet("Select top 0 * from m02PODet")
                                        For j = 0 To dt.Columns.Count - 1
                                            Dim strColName = dt.Columns(j).ColumnName
                                            bulkcopy.ColumnMappings.Add(strColName, dsDBColName.Tables(0).Columns(strColName).ToString)
                                        Next
                                        bulkcopy.WriteToServer(dt)
                                    End Using
                                End Using
                            End Using

                            Call cls00Common.pProcessNullFields("m02PODet", vpConnStr, "PoNumber='" & PoNumber & "'")

                            cls00Connection.UpdateData("UPDATE A SET A.PONumber=B.PONumber, A.PODetCode=C.Code
                                                        FROM m02SoPoDet_STID A 
                                                        INNER JOIN m02PO B ON A.POCustCode=B.CustCode
                                                        INNER JOIN m02PODet C ON A.StockID=C.RefType AND B.PONumber=C.PONumber AND A.POCurr=C.Currency
                                                        WHERE A.POCustCode='" & cls00Regional.String_Filter(GetDsValue(dsPO, "VenDorID", i)) & "' 
                                                        AND B.PONumber='" & PoNumber & "' AND A.Code IN (" & lsSOCode & ") 
                                                        AND IsNull(A.PoNumber, '')=''")
                        End If

                        Call cls02Po.UpdateEmptyDetailSequence()
                        Call cls02Po.RecalculatePOHeader(PoNumber)

                        Call Global.z02Po.m02Po.m02Po_Update(intSqlCode, False)
                        lsGeneratedPO.Add(PoNumber)
                    Catch ex As Exception
                        If Not lsGenPOFailVendor.Contains(GetDsValue(dsPO, "VendorID", i).Trim) Then lsGenPOFailVendor.Add(GetDsValue(dsPO, "VendorID", i).Trim)
                    End Try
                Next i
            End Using

            If lsGenPOInvalidVendor.Count > 0 Then
                Using f00PromptWithText As New f00PromptWithText
                    f00PromptWithText.Text = "INVALID VENDOR"
                    f00PromptWithText.lblTitle.Text = "Invalid Vendor"
                    f00PromptWithText.txtText.Text = String.Join(vbCrLf, lsGenPOInvalidVendor)
                    f00PromptWithText.ShowDialog()
                End Using
            End If
            If lsGenPOFailVendor.Count > 0 Then
                Using f00PromptWithText As New f00PromptWithText
                    f00PromptWithText.Text = "GENERATE FAIL"
                    f00PromptWithText.lblTitle.Text = "Generate Fail"
                    f00PromptWithText.txtText.Text = String.Join(vbCrLf, lsGenPOFailVendor)
                    f00PromptWithText.ShowDialog()
                End Using
            End If
            dsFieldLength.Clear()
            dsFieldLength.Dispose()

            If lsGenPOFailVendor.Count > 0 Or lsGenPOInvalidVendor.Count > 0 Then
                Return False
            Else
                Return True
            End If
        Catch ex As Exception
            MsgBox("<z02So.IndentGeneratePO> " & ex.Message)
        End Try
    End Function

    Private Sub generatePOCol(ByRef dt As DataTable)
        cls00Common.BulkCopyGenerateCol(dt, "PoNumber", "System.String")
        cls00Common.BulkCopyGenerateCol(dt, "SubCode", "System.String")
        cls00Common.BulkCopyGenerateCol(dt, "Sequence", "System.String")
        cls00Common.BulkCopyGenerateCol(dt, "MainRefCode", "System.String")
        cls00Common.BulkCopyGenerateCol(dt, "RefType", "System.String")
        cls00Common.BulkCopyGenerateCol(dt, "BillStatus", "System.String")
        cls00Common.BulkCopyGenerateCol(dt, "DeliverStatus", "System.String")
        cls00Common.BulkCopyGenerateCol(dt, "CostCode", "System.String")
        cls00Common.BulkCopyGenerateCol(dt, "ItemCode", "System.String")
        cls00Common.BulkCopyGenerateCol(dt, "DetailCode", "System.String")
        cls00Common.BulkCopyGenerateCol(dt, "Description", "System.String")
        cls00Common.BulkCopyGenerateCol(dt, "Currency", "System.String")
        cls00Common.BulkCopyGenerateCol(dt, "QuantityOrder", "System.Decimal")
        cls00Common.BulkCopyGenerateCol(dt, "QuantityIN", "System.Decimal")
        cls00Common.BulkCopyGenerateCol(dt, "QuantityBill", "System.Decimal")
        cls00Common.BulkCopyGenerateCol(dt, "UnitMs", "System.String")
        cls00Common.BulkCopyGenerateCol(dt, "UnitOriginal", "System.Decimal")
        cls00Common.BulkCopyGenerateCol(dt, "DiscP", "System.Decimal")
        cls00Common.BulkCopyGenerateCol(dt, "ValueOriginal", "System.Decimal")
        cls00Common.BulkCopyGenerateCol(dt, "AppliedBill", "System.Decimal")
        cls00Common.BulkCopyGenerateCol(dt, "LedgerCode", "System.String")
        cls00Common.BulkCopyGenerateCol(dt, "LedgerName", "System.String")
        cls00Common.BulkCopyGenerateCol(dt, "Comments", "System.String")
        cls00Common.BulkCopyGenerateCol(dt, "PartNo", "System.String")
        cls00Common.BulkCopyGenerateCol(dt, "SupplierPartNo", "System.String")
        cls00Common.BulkCopyGenerateCol(dt, "ProspectID", "System.String")
        cls00Common.BulkCopyGenerateCol(dt, "JobOrder", "System.String")
        cls00Common.BulkCopyGenerateCol(dt, "SubType", "System.String")
        cls00Common.BulkCopyGenerateCol(dt, "RefSQLCode", "System.Decimal")
        cls00Common.BulkCopyGenerateCol(dt, "RefDocNo", "System.String")
        cls00Common.BulkCopyGenerateCol(dt, "SpecialPrice", "System.Boolean")
        cls00Common.BulkCopyGenerateCol(dt, "EntryDate", "System.DateTime")
        cls00Common.BulkCopyGenerateCol(dt, "staffid", "System.String")
        cls00Common.BulkCopyGenerateCol(dt, "LastAddEdit", "System.DateTime")
        cls00Common.BulkCopyGenerateCol(dt, "LastAddEditStaff", "System.String")
    End Sub

#End Region

End Class
