Imports System.Data.SqlClient

Public Class z14StockTrans

    Public Function m14Stock_AddStockTransaction(ByVal pSTOCKID As String, ByVal pLOCATION As String, ByVal pSTKLOCA As String, ByVal pTRID As String,
                                                  ByVal pTRDATE As String, ByVal pTRTYPE As String, ByVal pSubTrType As String, ByVal pCTYPE As String,
                                                  ByVal pCCODE As String, ByVal pCNAME As String, ByVal pQTYOUT As Decimal, ByVal pQTYIN As Decimal,
                                                  ByVal pUCOST As Decimal, ByVal pTCOST As Decimal, ByVal pUPRICE As Decimal, ByVal pTPRICE As Decimal,
                                                  ByVal pOrigUnitPrice As Decimal, ByVal pREFER As String, ByVal pDocRef As String, ByVal pQtyBal As Decimal,
                                                  ByVal pUAVGCOST As Decimal, ByVal pUAvgCost_NoACM As Decimal, ByVal pCurrency As String, ByVal pStaffID As String) As Boolean
        Try
            Return m14Stock_AddStockTransaction(pSTOCKID, pLOCATION, pSTKLOCA, pTRID,
                                    pTRDATE, pTRTYPE, pSubTrType, pCTYPE,
                                    pCCODE, pCNAME, pQTYOUT, pQTYIN,
                                    pUCOST, pTCOST, pUPRICE, pTPRICE,
                                    pOrigUnitPrice, pREFER, pDocRef, pQtyBal,
                                    pUAVGCOST, pUAvgCost_NoACM, pCurrency, pStaffID, 0, 0, 0, 0, 0, "")
        Catch ex As Exception
            Throw ex
        End Try
    End Function



    Public Function m14Stock_AddStockTransaction(ByVal pSTOCKID As String, ByVal pLOCATION As String, ByVal pSTKLOCA As String, ByVal pTRID As String,
                                                  ByVal pTRDATE As String, ByVal pTRTYPE As String, ByVal pSubTrType As String, ByVal pCTYPE As String,
                                                  ByVal pCCODE As String, ByVal pCNAME As String, ByVal pQTYOUT As Decimal, ByVal pQTYIN As Decimal,
                                                  ByVal pUCOST As Decimal, ByVal pTCOST As Decimal, ByVal pUPRICE As Decimal, ByVal pTPRICE As Decimal,
                                                  ByVal pOrigUnitPrice As Decimal, ByVal pREFER As String, ByVal pDocRef As String, ByVal pQtyBal As Decimal,
                                                  ByVal pUAVGCOST As Decimal, ByVal pUAvgCost_NoACM As Decimal, ByVal pCurrency As String, ByVal pStaffID As String,
                                                  ByVal pExRate As Decimal, ByVal pValueOriginal As Decimal, ByVal pValueBase As Decimal, ByVal pUnitBase As Decimal,
                                                  ByVal pDiscP As Decimal, ByVal pPONO As String) As Boolean
        m14Stock_AddStockTransaction = False


        Dim initSqlCode As Decimal = cls00Common.InitSqlCode("m14StockTrans", "STOCKID", "STAFFID", vpStaffId, vpConnStr)
        If DBSetNull2Zero("m14StockTrans", "Code", initSqlCode, vpConnStr) = False Then MsgBox("NUMBER NULL TO 0 ERROR !")

        Dim conn As New SqlConnection(vpConnStr)

        Try
            Dim strSql As String = " UPDATE m14StockTrans SET " &
                                    " STOCKID=@STOCKID," &
                                    " LOCATION=@LOCATION ," &
                                    " STKLOCA=@STKLOCA ," &
                                    " TRID=@TRID," &
                                    " TRDATE=@TRDATE ," &
                                    " TRTYPE=@TRTYPE ," &
                                    " SubTrType=@SubTrType ," &
                                    " CTYPE=@CTYPE ," &
                                    " CCODE=@CCODE ," &
                                    " CNAME=@CNAME ," &
                                    " QTYOUT=@QTYOUT ," &
                                    " QTYIN=@QTYIN ," &
                                    " UCOST=@UCOST ," &
                                    " TCOST=@TCOST ," &
                                    " UPRICE=@UPRICE ," &
                                    " TPRICE=@TPRICE ," &
                                    " OrigUnitPrice=@OrigUnitPrice ," &
                                    " REFER=@REFER ," &
                                    " Remarks=@Remarks," &
                                    " DocRef=@DocRef ," &
                                    " QtyBal=@QtyBal ," &
                                    " UAVGCOST=@UAVGCOST ," &
                                    " UAvgCost_NoACM=@UAvgCost_NoACM ," &
                                    " Currency=@Currency,  " &
                                    " ExRate=@ExRate,  " &
                                    " ValueOriginal=@ValueOriginal,  " &
                                    " ValueBase=@ValueBase,  " &
                                    " UnitBase=@UnitBase,  " &
                                    " DiscP=@DiscP,  " &
                                    " PONO=@PONO,  " &
                                    " StaffID=@StaffID, " &
                                    " IsAvgEffector =@IsAvgEffector, " &
                                    " LastAddEditDate = GetDate() " &
                                    " WHERE Code =@Code "

            ' Establish Connection
            conn.Open()

            Dim dsFieldLength As DataSet = pGetTableFields("m14StockTrans", vpConnStr)

            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()

            cmdSql.CommandText = strSql
            ' Add Parameters

            cmdSql.Parameters.Add(New SqlParameter("@STOCKID", SqlDbType.NVarChar)).Value = Strings.Left(pSTOCKID, pGetFieldLength(dsFieldLength, "STOCKID"))
            cmdSql.Parameters.Add(New SqlParameter("@LOCATION", SqlDbType.NVarChar)).Value = Strings.Left(pLOCATION, pGetFieldLength(dsFieldLength, "LOCATION"))
            cmdSql.Parameters.Add(New SqlParameter("@STKLOCA", SqlDbType.NVarChar)).Value = Strings.Left(pSTKLOCA, pGetFieldLength(dsFieldLength, "STKLOCA"))
            cmdSql.Parameters.Add(New SqlParameter("@TRID", SqlDbType.NVarChar)).Value = Strings.Left(pTRID, pGetFieldLength(dsFieldLength, "pTRID"))

            If IsDate(pTRDATE) Then
                cmdSql.Parameters.Add(New SqlParameter("@TRDATE", SqlDbType.DateTime)).Value = CDate(pTRDATE)
            Else
                cmdSql.Parameters.Add(New SqlParameter("@TRDATE", SqlDbType.DateTime)).Value = DBNull.Value
            End If

            cmdSql.Parameters.Add(New SqlParameter("@TRTYPE", SqlDbType.NVarChar)).Value = Strings.Left(pTRTYPE, pGetFieldLength(dsFieldLength, "TRTYPE"))
            cmdSql.Parameters.Add(New SqlParameter("@SubTrType", SqlDbType.NVarChar)).Value = Strings.Left(pSubTrType, pGetFieldLength(dsFieldLength, "SubTrType"))
            cmdSql.Parameters.Add(New SqlParameter("@CTYPE", SqlDbType.NVarChar)).Value = Strings.Left(pCTYPE, pGetFieldLength(dsFieldLength, "CTYPE"))
            cmdSql.Parameters.Add(New SqlParameter("@CCODE", SqlDbType.NVarChar)).Value = Strings.Left(pCCODE, pGetFieldLength(dsFieldLength, "CCODE"))
            cmdSql.Parameters.Add(New SqlParameter("@CNAME", SqlDbType.NVarChar)).Value = Strings.Left(pCNAME, pGetFieldLength(dsFieldLength, "CNAME"))
            cmdSql.Parameters.Add(New SqlParameter("@QTYOUT", SqlDbType.Decimal)).Value = pQTYOUT
            cmdSql.Parameters.Add(New SqlParameter("@QTYIN", SqlDbType.Decimal)).Value = pQTYIN
            cmdSql.Parameters.Add(New SqlParameter("@UCOST", SqlDbType.Decimal)).Value = pUCOST
            If pTCOST < 0 Then
                pTCOST = pTCOST * -1
            End If
            cmdSql.Parameters.Add(New SqlParameter("@TCOST", SqlDbType.Decimal)).Value = pTCOST
            cmdSql.Parameters.Add(New SqlParameter("@UPRICE", SqlDbType.Decimal)).Value = pUPRICE
            cmdSql.Parameters.Add(New SqlParameter("@TPRICE", SqlDbType.Decimal)).Value = pTPRICE
            cmdSql.Parameters.Add(New SqlParameter("@OrigUnitPrice", SqlDbType.Decimal)).Value = pOrigUnitPrice
            cmdSql.Parameters.Add(New SqlParameter("@REFER", SqlDbType.NVarChar)).Value = Strings.Left(pREFER, pGetFieldLength(dsFieldLength, "REFER"))
            cmdSql.Parameters.Add(New SqlParameter("@DocRef", SqlDbType.NVarChar)).Value = Strings.Left(pDocRef, pGetFieldLength(dsFieldLength, "DocRef"))
            cmdSql.Parameters.Add(New SqlParameter("@Remarks", SqlDbType.NVarChar)).Value = Strings.Left(pREFER, pGetFieldLength(dsFieldLength, "Remarks"))

            cmdSql.Parameters.Add(New SqlParameter("@QtyBal", SqlDbType.Decimal)).Value = pQtyBal
            cmdSql.Parameters.Add(New SqlParameter("@UAVGCOST", SqlDbType.Decimal)).Value = pUAVGCOST
            cmdSql.Parameters.Add(New SqlParameter("@UAvgCost_NoACM", SqlDbType.Decimal)).Value = pUAvgCost_NoACM
            cmdSql.Parameters.Add(New SqlParameter("@Currency", SqlDbType.NVarChar)).Value = Strings.Left(pCurrency, pGetFieldLength(dsFieldLength, "Currency"))
            cmdSql.Parameters.Add(New SqlParameter("@ExRate", SqlDbType.Decimal)).Value = pExRate
            cmdSql.Parameters.Add(New SqlParameter("@ValueOriginal", SqlDbType.Decimal)).Value = pValueOriginal
            cmdSql.Parameters.Add(New SqlParameter("@ValueBase", SqlDbType.Decimal)).Value = pValueBase
            cmdSql.Parameters.Add(New SqlParameter("@UnitBase", SqlDbType.Decimal)).Value = pUnitBase
            cmdSql.Parameters.Add(New SqlParameter("@PONO", SqlDbType.NVarChar)).Value = pPONO
            cmdSql.Parameters.Add(New SqlParameter("@DiscP", SqlDbType.Decimal)).Value = pDiscP
            cmdSql.Parameters.Add(New SqlParameter("@StaffID", SqlDbType.NVarChar)).Value = Strings.Left(pStaffID, pGetFieldLength(dsFieldLength, "StaffID"))

            '          cmdSql.Parameters.Add(New SqlParameter("@BFUavgCost_NoACM", SqlDbType.Decimal)).Value = 0

            Dim isAvgEffector As Boolean = False

            If pTRTYPE = "DIIN" Or pTRTYPE = "DIOT" Or pTRTYPE = "GRNT" Or pTRTYPE = "APIN" Or pTRTYPE = "JOBS" Then
                isAvgEffector = True
            Else
                'If pTRTYPE = "ARIN" Then
                '    Using ds = cls00Connection.getDataSet("Select * From m02SalesDet where Reftype = '" & cls00Regional.String_Filter(pSTOCKID) & "' and VoucherNumber ='" & pREFER & "'")
                '        'If pUAVGCOST <> Format2Value(GetDsValue(ds, "AvgCost")) Then
                '        '    isAvgEffector = True
                '        'End If
                '    End Using
                'End If
            End If
            cmdSql.Parameters.Add(New SqlParameter("@IsAvgEffector", SqlDbType.Bit)).Value = isAvgEffector

            cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal)).Value = initSqlCode

            ' Execute Query
            cmdSql.ExecuteNonQuery()

            dsFieldLength.Clear()
            dsFieldLength.Dispose()

            m14Stock_AddStockTransaction = True
        Catch ex As Exception
            cls07Maintain.ErrorLog_Insert("Add_Trans", 1, ex.Message, "m14Stock_AddStockTransaction", pREFER)
            Throw ex
        Finally
            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        End Try
    End Function

    Public Function m14Stock_DeleteTransaction(ByVal pVoucherNumber As String, ByVal pStockID As String) As Boolean
        m14Stock_DeleteTransaction = False
        Try
            pVoucherNumber = cls00Regional.String_Filter(pVoucherNumber)
            pStockID = cls00Regional.String_Filter(pStockID)


            ''Update lastadeditdate for reprocess avgcost purpose
            ''Update next Transaction LastAddEditDate

            Using ds = cls00Connection.getDataSet(
                "Select Top 1 * From m14StockTrans where StockID = '" & pStockID & "' and 
                TrDate > ( Select Top 1  TrDate  From m14StockTrans where StockID = '" & pStockID & "' and  Refer = '" & pVoucherNumber & "'   order by TRDATE ,  code desc) and 
                Code > ( Select Top 1  Code  From m14StockTrans where StockID = '" & pStockID & "' and  Refer = '" & pVoucherNumber & "'  order by TRDATE , code desc)
                order by TRDATE , code ")

                If RowCount(ds) > 0 Then
                    cls00Connection.UpdateData("Update m14StockTrans Set LastAddEditDate = GetDate() where code = " & GetDsValue(ds, "code") & " ")
                End If
            End Using


            Dim vSql = "DELETE FROM m14StockTrans Where REFER = '" & pVoucherNumber & "' and StockID ='" & pStockID & "'"
            cls00Connection.UpdateData(vSql)


            m14Stock_DeleteTransaction = True

        Catch ex As Exception
            cls07Maintain.ErrorLog_Insert("Delete_Trans", 1, ex.Message, "m14Stock_DeleteTransaction", pVoucherNumber & "-" & pStockID)
            Throw ex
        End Try
    End Function


    ''Remove isAfterInitDate condition , not match with stock master logic 
    Public Function pProcessAvgNoACM(ByVal pstockID As String, ByVal pCutOffDate As String) As Boolean
        pProcessAvgNoACM = False
        Try
            pstockID = cls00Regional.String_Filter(pstockID)

            '' Get last process Data
            ' Dim initDate As String = ""
            Dim ProcessDate As String = ""

            Dim ProcessCostvalue As Double = 0
            Dim ProcessQty As Double = 0

            '  For Future   
            'Dim avgCost As Double = 0

            Dim avgCost_NOACM As Double = 0
            Dim minTrDate As String = ""

            Using dsLocation = cls00Connection.getDataSet("Select * From m14StockOnhand where StockID = '" & pstockID & "'")
                If RowCount(dsLocation) > 0 Then
                    For i = 0 To RowCount(dsLocation) - 1
                        Dim sqlLocation As String = "
                          Update m14StockTrans Set isAfterInitDate = Case When 
                          TrDate >= (Select DateDiff From m14StockOnhand   where StockID = '" & pstockID & "' and Location = '" & GetDsValue(dsLocation, "Location", i) & "'
                                     and StkLoca = '" & GetDsValue(dsLocation, "StkLoca", i) & "')  then 1 else 0 end 
                                     where StockID = '" & pstockID & "' and Location = '" & GetDsValue(dsLocation, "Location", i) & "'
                                     And StkLoca = '" & GetDsValue(dsLocation, "StkLoca", i) & "'"
                        ''Update trasaction to process greater than init date
                        cls00Connection.UpdateData(sqlLocation)
                    Next
                End If
            End Using

            Using dsProcessDate = cls00Connection.getDataSet("Select ProcessDate_NOACM ProcessDate From m14Stock where StockID = '" & pstockID & "'")
                If RowCount(dsProcessDate) > 0 Then
                    ProcessDate = GetDsValue(dsProcessDate, "ProcessDate")
                End If
            End Using

            Dim sql As String = "Select min(TrDate) TrDate from m14StockTrans where 1 =1 " ' isAfterInitDate = 1 "
            Dim sqlchk As String = "Select * from m14StockTrans where 1 =1 " ' isAfterInitDate = 1  "
            If IsDate(ProcessDate) Then
                sql = sql & " and LastAddEditDate >= Convert(DateTime, '" & ProcessDate & "' , 103 ) "
                sqlchk = sqlchk & " and LastAddEditDate >= Convert(DateTime, '" & ProcessDate & "' , 103 ) "
            End If

            Using ds = cls00Connection.getDataSet(sqlchk)

                If RowCount(ds) = 0 Then
                    ''Nothing to process 
                    Exit Function
                    pProcessAvgNoACM = True
                End If
            End Using

            Using ds = cls00Connection.getDataSet(sql)
                If RowCount(ds) > 0 Then
                    minTrDate = GetDsValue(ds, "TrDate")

                End If
            End Using

            If IsDate(minTrDate) Then
                Using ds = cls00Connection.getDataSet("Select SUM(isNUll (qtyIN , 0 ) - isNUll(qtyOut , 0 ) ) cutoffQty From m14StockTrans where StockID = '" & pstockID & "' and
                                                   TrDate < Convert(DateTime , '" & minTrDate & "', 103)") ' and  isAfterInitDate = 1 ")
                    If RowCount(ds) > 0 Then
                        ProcessQty = Format2Value(GetDsValue(ds, "cutoffQty"))
                    End If
                End Using


                ''Select Top 1  UAvgcost_NOACM  processAvgCost From m14StockTrans where StockID = '" & pstockID & "' and
                ' TrDate <Convert(DateTime , '" & minTrDate & "', 103) and isAfterInitDate = 1 order by Trdate desc , code desc "
                Using ds = cls00Connection.getDataSet("Select Top 1  UAvgcost_NOACM  processAvgCost From m14StockTrans where StockID = '" &
                                                      pstockID & "' and
                                                      TrDate < Convert(DateTime , '" & minTrDate & "', 103) order by Trdate desc , code desc ")
                    If RowCount(ds) > 0 Then
                        ProcessCostvalue = Format2Value(GetDsValue(ds, "processAvgCost")) * ProcessQty
                        avgCost_NOACM = Format2Value(GetDsValue(ds, "processAvgCost"))
                    End If
                End Using
            End If

            sql = "Update A set A.DocuUAvgCost_NOACM  = B.Value / B.QtyIn
                   From    m14Stocktrans A Inner JOin m14GrnDet B on 
                    A.StockID = B.StockID and  A.Location = B.Location  And A.StkLoca = B.StkLoca and A.QtyIn = B.QtyIn  and  A.Refer = B.GRNote                
                 and abs( A.TCost ) =  abs ( B.Value + B.AddVal  ) 
                      where A.StockID  = '" & pstockID & "'"

            cls00Connection.UpdateData(sql)


            sql = "Select * From m14StockTrans where   stockID = '" & pstockID & "' " 'and   isAfterInitDate = 1 "

            If IsDate(minTrDate) Then
                sql = sql & "and  TrDate >= Convert(DateTime , '" & minTrDate & "', 103) "
            End If

            'If IsDate(pCutOffDate) Then
            '    sql = sql & "and  TrDate <= Convert(DateTime , '" & pCutOffDate & "', 103) "
            'End If

            sql = sql & " order by trdate ,code "



            Dim negativeOnhand As List(Of String) = New List(Of String)

            Using ds = cls00Connection.getDataSet(sql)
                If RowCount(ds) > 0 Then
                    For i = 0 To RowCount(ds) - 1
                        sql = ""
                        Dim sqlValue As String = ""
                        Dim costValue As Double = 0
                        Dim qty As Double = 0

                        Dim TrType As String = GetDsValue(ds, "TrType", i)
                        TrType = TrType.ToUpper

                        If TrType = "GT20" Or TrType = "GTIN" Or TrType = "GTOT" Or TrType = "GTIN" Then
                            cls00Connection.UpdateData("Update m14StockTrans Set UAvgCost_NoACM = " & avgCost_NOACM &
                                                       " where Code = " & GetDsValue(ds, "code", i) & "")
                            Continue For
                        End If


                        If GetDsValue(ds, "IsAvgEffector", i) = True Then
                            Select Case TrType

                                Case "GRNT"

                                    costValue = Format2Value(GetDsValue(ds, "DocuUAvgCost_NOACM", i)) * Format2Value(GetDsValue(ds, "QtyIn", i))
                                    qty = Format2Value(GetDsValue(ds, "QtyIn", i))
                                    ProcessCostvalue = (ProcessCostvalue + costValue)
                                    ProcessQty = ProcessQty + qty
                                    If ProcessCostvalue = 0 Or ProcessQty = 0 Then
                                        avgCost_NOACM = costValue / qty
                                    Else
                                        avgCost_NOACM = ProcessCostvalue / ProcessQty
                                    End If

                                    If ProcessQty = 0 Then
                                        For a = 0 To negativeOnhand.Count - 1
                                            cls00Connection.UpdateData("Update m14StockTrans Set UAvgCost_NoACM = " & avgCost_NOACM & " where Code = " & negativeOnhand(a) & "")
                                        Next
                                        ProcessCostvalue = 0
                                        negativeOnhand = New List(Of String)
                                    End If


                                Case "DIIN"
                                    costValue = Format2Value(GetDsValue(ds, "UCOST", i)) * Format2Value(GetDsValue(ds, "QtyIn", i))
                                    qty = Format2Value(GetDsValue(ds, "QtyIn", i))
                                    ProcessCostvalue = (ProcessCostvalue + costValue)
                                    ProcessQty = ProcessQty + qty
                                    If ProcessCostvalue = 0 Or ProcessQty = 0 Then
                                        avgCost_NOACM = costValue / qty
                                    Else
                                        avgCost_NOACM = ProcessCostvalue / ProcessQty
                                    End If

                                Case "DIOT" 'Or TrType = "TRIN" Or TrType = "TROT"
                                    costValue = Format2Value(GetDsValue(ds, "UCOST", i)) * (Format2Value(GetDsValue(ds, "QtyOut", i)) * -1)
                                    qty = Format2Value(GetDsValue(ds, "QtyOut", i)) * -1

                                    ProcessCostvalue = (ProcessCostvalue + costValue)
                                    ProcessQty = ProcessQty + qty
                                    If ProcessCostvalue = 0 Or ProcessQty = 0 Then
                                        avgCost_NOACM = costValue / qty
                                    Else
                                        avgCost_NOACM = ProcessCostvalue / ProcessQty
                                    End If


                                    ''For future 
                                    'Case "JOBS"
                                    '    sql = " Select EntryStaff From m09JobSheet where JobSheetNo = Refer"


                                    'Case "APIN"
                                    '    sql = " Select STAFFID From m02Payable where VoucherNumber  = Refer "
                                    ''Case "EATS"
                                    '    sql = " Select EntryStaff From m02SO where SONUmber  = Refer "
                                    'Case "ASBL"
                                    '    sql = " Select EntryStaff From m14KitAssembly where WKORder  = Refer "
                                    'Case "ZWWO"
                                    '    sql = " Select EntryStaff From m19WorkORder where WorkOrderID = Refer"
                                    'Case "GTIN" Or TrType = "GT20"
                                    '    sql = " Select EntryStaff From m14GTN where GTNote  = Refer "

                            End Select

                            'If sql <> "" Then
                            '    Using dsValue = cls00Connection.getDataSet(sql)
                            '        If RowCount(ds) > 0 Then

                            '            If RowCount(ds) > 1 Then
                            '                costValue = Format2Value(GetDsValue(dsValue, "CostValue"))
                            '                qty = Format2Value(GetDsValue(dsValue, "Qty"))
                            '                ProcessCostvalue = (ProcessCostvalue + costValue)
                            '                ProcessQty = ProcessQty + ProcessQty
                            '                avgCost_NOACM = ProcessCostvalue / ProcessQty
                            '            Else
                            '                costValue = Format2Value(GetDsValue(dsValue, "CostValue"))
                            '                qty = Format2Value(GetDsValue(dsValue, "Qty"))
                            '                ProcessCostvalue = (ProcessCostvalue + costValue)
                            '                ProcessQty = ProcessQty + ProcessQty
                            '                avgCost_NOACM = ProcessCostvalue / ProcessQty
                            '            End If

                            '        End If
                            '    End Using
                            'End If


                            cls00Connection.UpdateData("Update m14StockTrans Set UAvgCost_NoACM = " & avgCost_NOACM & " where Code = " & GetDsValue(ds, "code", i) & "")

                        Else
                            ProcessCostvalue = ProcessCostvalue + (avgCost_NOACM * (Format2Value(GetDsValue(ds, "QtyIn", i)) - Format2Value(GetDsValue(ds, "QtyOut", i))))
                            ProcessQty = ProcessQty + (Format2Value(GetDsValue(ds, "QtyIn", i)) - Format2Value(GetDsValue(ds, "QtyOut", i)))
                            If ProcessQty < 0 Then
                                negativeOnhand.Add(GetDsValue(ds, "code", i))
                            End If

                            cls00Connection.UpdateData("Update m14StockTrans Set UAvgCost_NoACM = " & avgCost_NOACM & " where Code = " & GetDsValue(ds, "code", i) & "")
                        End If
                        Windows.Forms.Application.DoEvents()
                    Next
                End If
            End Using

            cls00Connection.UpdateData("Update m14Stock Set ProcessDate_NOACM = GetDate() where StockID = '" & pstockID & "'")



            Using ds1 = cls00Connection.getDataSet("Select Top 1 UAvgCost_NoACM From m14StockTrans where StockID = '" & pstockID & "'  
                                                    order by trdate desc , code desc ")
                If RowCount(ds1) > 0 Then
                    cls00Connection.UpdateData(" Update m14Stock Set AVGCOST_NOACM = " & Format2Value(GetDsValue(ds1, "UAvgCost_NoACM")) &
                                               " , CostValue_NoACM = onhand * " & Format2Value(GetDsValue(ds1, "UAvgCost_NoACM")) &
                                               " where StockID = '" & pstockID & "'")
                End If

            End Using

            pProcessAvgNoACM = True
        Catch ex As Exception
            cls07Maintain.ErrorLog_Insert("Process_ACM", 1, ex.Message, "pProcessAvgNoACM", pstockID)
        End Try
    End Function


End Class
