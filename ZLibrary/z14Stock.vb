Option Explicit On

Imports ZLibrary
Imports ZLibrary.mGlobal
Imports System.Data.SqlClient
Imports ZSelection
Imports System.Windows.Forms

Public Class z14Stock

#Region "STOCK"
    'Used in PackList, Sales Invoice, Quotation
    Public Function isModEqualZero(ByVal pQuantity As Double, ByVal StockID As String) As Boolean
        isModEqualZero = False
        Try
            Dim strSql As String = "Select multiplyOrderQty From m14Stock Where StockID = '" & cls00Regional.String_Filter(StockID) & "'"
            Dim tempDs As DataSet
            tempDs = cls00Connection.getDataSet(strSql)
            If RowCount(tempDs) = 0 Then Exit Function

            If vpptxtDefineDecimalOnQty > 0 Then
                isModEqualZero = True
                Exit Function
            End If

            If (pQuantity Mod Format2Value(GetDsValue(tempDs, "multiplyOrderQty"))) = 0 Then
                isModEqualZero = True
            End If

        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Function ExceedMaxMinPriceCheck(ByVal vStockId As String, ByVal vStockPrice As Decimal, ByRef vTxtBox As Object, Optional vCustID As String = "", Optional pIsPrompt As Boolean = True) As Boolean
        Dim vSqlStr As String = "Select VALUE from m07Parameter WHERE Name = 'ZSTOCK-PRICE-CONTROL'"
        Dim vDsParameter As DataSet = cls00Connection.getDataSet(vSqlStr, vpConnStr)
        Dim vSqlStr2 As String = "Select StockId,MinPrice,MaxPrice From m14Stock Where StockID = '" & vStockId & "' "
        Dim vDsStockMaxMin As DataSet = cls00Connection.getDataSet(vSqlStr2, vpConnStr)
        Dim vSqlStr3 As String = "Select AllowLowerMinSelling, LowerMinSellingPCT From m03Company Where Id = '" & vCustID & "' "
        Dim vDsCompanyMoreInfo As DataSet = cls00Connection.getDataSet(vSqlStr3, vpConnStr)
        Dim vParameter As String = ""

        'if both ds has results
        ExceedMaxMinPriceCheck = True
        If vDsParameter.Tables(0).Rows.Count > 0 And vDsStockMaxMin.Tables(0).Rows.Count > 0 Then
            vParameter = GetDsValue(vDsParameter, "VALUE")
            If vParameter <> "" Then
                'If Controls are Set to Y
                'Control Max Price
                If Mid(vParameter, 1, 1) = "Y" Then
                    If vStockPrice > Val(GetDsValue(vDsStockMaxMin, "MaxPrice")) And Val(GetDsValue(vDsStockMaxMin, "MaxPrice")) <> 0 Then
                        'Check If Allow Excess
                        If Mid(vParameter, 2, 1) = "Y" Then
                            'Check if Security Login Required
                            If Mid(vParameter, 3, 1) = "Y" Then
                                'Proceed With Login
                                cls00Regional.ClearAllSearchItems()
                                vpSearchItem1 = ""
                                vpSearchItem2 = ""
                                vpSearchItem3 = "EXCEED MAX PRICE"
                                vpSearchItem4 = "x0207ExceedMaxMinPrice"
                                vpSearchItem5 = "m05GroupAuthority2"

                                Dim f00Security As New f00Security
                                f00Security.Text = "EXCEED MIN/MAX PRICE RIGHT"
                                f00Security.ShowDialog()
                                If vpError = True Then ExceedMaxMinPriceCheck = False
                                If ExceedMaxMinPriceCheck = False Then
                                    'No Access Rights
                                    If pIsPrompt Then vTxtBox.Focus()
                                    'Exit Sub
                                End If
                                f00Security.Close()
                                f00Security.Dispose()
                            Else
                                'Proceed without Login
                            End If
                        Else
                            'Do not allow Excess
                            ExceedMaxMinPriceCheck = False
                            If pIsPrompt Then MsgBox("You are not allowed to Exceed Max Price!")
                            If pIsPrompt Then vTxtBox.Focus()
                        End If
                    End If
                End If

                'Control Min Price
                If Mid(vParameter, 4, 1) = "Y" Then
                    If IIf(GetDsValue(vDsCompanyMoreInfo, "AllowLowerMinSelling") = "", False, GetDsValue(vDsCompanyMoreInfo, "AllowLowerMinSelling")) = True Then
                        Dim vAllowLowerMinPrice As Decimal = 0
                        vAllowLowerMinPrice = Format2Value((1 - (GetDsValue(vDsCompanyMoreInfo, "LowerMinSellingPCT") / 100)) * Val(GetDsValue(vDsStockMaxMin, "MinPrice")))
                        If vStockPrice < vAllowLowerMinPrice And Val(GetDsValue(vDsStockMaxMin, "MinPrice")) <> 0 Then
                            'Check If Allow Excess
                            If Mid(vParameter, 5, 1) = "Y" Then
                                'Check if Security Login Required
                                If Mid(vParameter, 6, 1) = "Y" Then
                                    'Proceed With Login
                                    cls00Regional.ClearAllSearchItems()
                                    vpSearchItem1 = ""
                                    vpSearchItem2 = ""
                                    vpSearchItem3 = "BELOW MIN PRICE"
                                    vpSearchItem4 = "x0207ExceedMaxMinPrice"
                                    vpSearchItem5 = "m05GroupAuthority2"
                                    Dim f00Security As New f00Security
                                    f00Security.Text = "EXCEED MIN/MAX PRICE RIGHT"
                                    f00Security.ShowDialog()
                                    If vpError = True Then ExceedMaxMinPriceCheck = False
                                    If ExceedMaxMinPriceCheck = False Then
                                        'No Access Rights
                                        If pIsPrompt Then vTxtBox.Focus()
                                        'Exit Sub
                                    End If
                                    f00Security.Close()
                                    f00Security.Dispose()
                                Else
                                    'Proceed without Login
                                End If
                            Else
                                'Do not allow Excess
                                ExceedMaxMinPriceCheck = False
                                If pIsPrompt Then MsgBox("You are not allowed to set Below Min Price!")
                                If pIsPrompt Then vTxtBox.Focus()
                            End If
                        End If
                    Else
                        If vStockPrice < Val(GetDsValue(vDsStockMaxMin, "MinPrice")) And Val(GetDsValue(vDsStockMaxMin, "MinPrice")) <> 0 Then
                            'Check If Allow Excess
                            If Mid(vParameter, 5, 1) = "Y" Then
                                'Check if Security Login Required
                                If Mid(vParameter, 6, 1) = "Y" Then
                                    'Proceed With Login
                                    cls00Regional.ClearAllSearchItems()
                                    vpSearchItem1 = ""
                                    vpSearchItem2 = ""
                                    vpSearchItem3 = "BELOW MIN PRICE"
                                    vpSearchItem4 = "x0207ExceedMaxMinPrice"
                                    vpSearchItem5 = "m05GroupAuthority2"
                                    Dim f00Security As New f00Security
                                    f00Security.Text = "EXCEED MIN/MAX PRICE RIGHT"
                                    f00Security.ShowDialog()
                                    If vpError = True Then ExceedMaxMinPriceCheck = False
                                    If ExceedMaxMinPriceCheck = False Then
                                        'No Access Rights
                                        If pIsPrompt Then vTxtBox.Focus()
                                        'Exit Sub
                                    End If
                                    f00Security.Close()
                                    f00Security.Dispose()
                                Else
                                    'Proceed without Login
                                End If
                            Else
                                'Do not allow Excess
                                ExceedMaxMinPriceCheck = False
                                If pIsPrompt Then MsgBox("You are not allowed to set Below Min Price!")
                                If pIsPrompt Then vTxtBox.Focus()
                            End If
                        End If
                    End If
                End If

                cls00Regional.ClearAllSearchItems()
            End If
        End If

    End Function

    ' This function is to check whether the StockId exist in m14Stock table
    Public Function StockID_Exist(ByVal pStockID As String) As Boolean
        StockID_Exist = False ' Initialize the default value

        Dim ds14StockSel As DataSet

        Try
            ds14StockSel = cls00Connection.getDataSet("SELECT * FROM m14Stock WHERE StockID = N'" & cls00Regional.String_Filter(pStockID) & "' ", vpConnStr)

            If ds14StockSel.Tables(0).Rows.Count <= 0 Then
                StockID_Exist = False
            Else
                StockID_Exist = True
            End If

            ds14StockSel.Clear()
            ds14StockSel.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Function Class_Exist(ByVal pStkClass As String) As Boolean
        Class_Exist = False ' Initialize the default value

        Dim ds14StkClass As DataSet

        Try
            ds14StkClass = cls00Connection.getDataSet("SELECT * FROM m14StkClass WHERE StkClass = N'" & cls00Regional.String_Filter(pStkClass) & "' ", vpConnStr)

            If ds14StkClass.Tables(0).Rows.Count <= 0 Then
                Class_Exist = False
            Else
                Class_Exist = True
            End If

            ds14StkClass.Clear()
            ds14StkClass.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14Stock_Class_Exist> " & ex.Message)
        End Try
    End Function
    ' This function to check the existence between the StockId and the another field which is defined when calling _
    ' this function
    Public Function StockID_Exist(ByVal pStockId As String, ByVal pFieldName As String, ByVal pFieldValue As String) As Boolean
        StockID_Exist = False ' Initialize the default value

        Dim ds14StockSel As DataSet

        Try
            ds14StockSel = cls00Connection.getDataSet("SELECT * FROM m14Stock " _
                         & "WHERE StockID = N'" & cls00Regional.String_Filter(pStockId) & "' " _
                         & "AND " & pFieldName & " = '" & cls00Regional.String_Filter(pFieldValue) & "' ", vpConnStr)

            If ds14StockSel.Tables(0).Rows.Count <= 0 Then
                StockID_Exist = False
            Else
                StockID_Exist = True
            End If
        Catch ex As Exception

        End Try
    End Function
    ' This function to check whether the Barcode exist in m14Stock table
    Public Function Barcode_Exist(ByVal pStockID As String, Optional ByRef pMsgStr As String = "") As Boolean
        Barcode_Exist = False ' Initialize the default value

        Dim ds14StockSel As DataSet

        Try
            ds14StockSel = cls00Connection.getDataSet("SELECT Barcode, StockId FROM m14Stock WHERE Barcode = N'" & cls00Regional.String_Filter(pStockID) & "' ", vpConnStr)

            If ds14StockSel.Tables(0).Rows.Count <= 0 Then
                Barcode_Exist = False
            Else
                Barcode_Exist = True
                pMsgStr = "Same Barcode Exist as StockId: " & ds14StockSel.Tables(0).Rows(0)!StockId.ToString
            End If

            ds14StockSel.Clear()
            ds14StockSel.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14Stock_StockID_Exist> " & ex.Message)
        End Try
    End Function
    Public Function m14Stock_Barcode(ByVal pStockID As String) As String
        m14Stock_Barcode = ""
        Try
            Dim strSql As String
            Dim dsTemp As New DataSet

            strSql = "SELECT Barcode FROM M14STOCK WHERE StockID = N'" & cls00Regional.String_Filter(pStockID) & "'"
            dsTemp = cls00Connection.getDataSet(strSql)

            If RowCount(dsTemp) = 0 Then
                m14Stock_Barcode = ""
            Else
                m14Stock_Barcode = GetDsValue(dsTemp, "Barcode")
            End If

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14Stock_Barcode> " & ex.Message)
        End Try
    End Function
    ' This function to check whether the PartNo exist in m14Stock table
    Public Function PartNo_Exist(ByVal PartNo As String) As Boolean
        PartNo_Exist = False ' Initialize the default value

        Dim ds14StockSel As DataSet

        Try
            ds14StockSel = cls00Connection.getDataSet("SELECT * FROM m14Stock WHERE PartNo = N'" & cls00Regional.String_Filter(PartNo) & "' ", vpConnStr)

            If ds14StockSel.Tables(0).Rows.Count <= 0 Then
                PartNo_Exist = False
            Else
                PartNo_Exist = True
            End If

            ds14StockSel.Clear()
            ds14StockSel.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14Stock_PartNo_Exist> " & ex.Message)
        End Try
    End Function

    Public Function m14Stock_POSCost(ByVal pStockID As String) As Double
        m14Stock_POSCost = 0
        Using ds = cls00Connection.getDataSet("Select isnull(PosCost,0) PosCost from m14Stock where StockID='" & cls00Regional.String_Filter(pStockID) & "'")
            If RowCount(ds) > 0 Then
                m14Stock_POSCost = Format2Value(GetDsValue(ds, "PosCost"))
            End If
        End Using
    End Function

    Public Function m14Stock_POSGSTInclusive(ByVal pStockID As String) As String
        m14Stock_POSGSTInclusive = ""
        Try
            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT POSGstInclusive FROM m14Stock WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "'")

            m14Stock_POSGSTInclusive = GetDsValue(dsTemp, "POSGstInclusive")

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14Stock_POSGSTInclusive> " & ex.Message)
        End Try
    End Function

    Public Function m14Stock_SsLdgr(ByVal pStockID As String) As String
        m14Stock_SsLdgr = ""

        Dim dsTemp As New DataSet
        Try
            dsTemp = cls00Connection.getDataSet("SELECT SsLdgr FROM m14Stock WHERE StockID = N'" & cls00Regional.String_Filter(pStockID) & "' ", vpConnStr)

            If RowCount(dsTemp) > 0 Then
                m14Stock_SsLdgr = GetDsValue(dsTemp, "SsLdgr")
            End If

            If m14Stock_SsLdgr = "" Then
                m14Stock_SsLdgr = vppLedgerStockSales
            End If

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14StockSsLdgr> " & ex.Message)
        End Try
    End Function

    Public Function m14Stock_CgLdgr(ByVal pStockID As String) As String
        m14Stock_CgLdgr = ""
        Dim vDsTemp As New DataSet
        Try
            vDsTemp = cls00Connection.getDataSet("SELECT CgLdgr FROM M14STOCK WHERE StockID = N'" & cls00Regional.String_Filter(pStockID) & "'", vpConnStr)
            If vDsTemp.Tables(0).Rows.Count <= 0 Then
                m14Stock_CgLdgr = ""
            Else
                m14Stock_CgLdgr = vDsTemp.Tables(0).Rows(0)!CgLdgr.ToString
            End If
            vDsTemp.Clear()
            vDsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14Stock_CgLdgr> " & ex.Message)
        End Try
    End Function

    Public Function m14Stock_Sssuld(ByVal pStockID As String) As String
        m14Stock_Sssuld = ""
        Dim vDsTemp As New DataSet
        Try
            vDsTemp = cls00Connection.getDataSet("SELECT Sssuld FROM M14STOCK WHERE StockID = N'" & cls00Regional.String_Filter(pStockID) & "'", vpConnStr)
            If vDsTemp.Tables(0).Rows.Count <= 0 Then
                m14Stock_Sssuld = ""
            Else
                m14Stock_Sssuld = GetDsValue(vDsTemp, "Sssuld")
            End If
            vDsTemp.Clear()
            vDsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14Stock_CgLdgr> " & ex.Message)
        End Try
    End Function

    Public Function m14Stock_StockID_Exist(ByVal pStockID As String) As Boolean
        Try
            Dim vpDs14StockSel As New DataSet
            m14Stock_StockID_Exist = False

            vpDs14StockSel = cls00Connection.getDataSet("SELECT * FROM M14Stock WHERE StockID = N'" & cls00Regional.String_Filter(pStockID) & "'", vpConnStr)
            If vpDs14StockSel.Tables(0).Rows.Count <= 0 Then
                If vpMod3404 AndAlso Trim(vpMainCompNo) <> "" Then
                    Dim strMainCompConn As String = cls00Connection.setConnStrReturn("", vpMainCompNo)
                    vpDs14StockSel = cls00Connection.getDataSet("SELECT * FROM M14STOCK WHERE StockID = N'" & cls00Regional.String_Filter(pStockID) & "'", strMainCompConn)

                    If RowCount(vpDs14StockSel) > 0 Then
                        m14Stock_StockID_Exist = True
                    End If
                End If
            Else
                m14Stock_StockID_Exist = True
            End If
            vpDs14StockSel.Clear()
            vpDs14StockSel.Dispose()
        Catch ex As Exception
            Throw ex
            m14Stock_StockID_Exist = False
        End Try
    End Function

    Public Function m14StockIncomingPoPiNumber_Exist(ByVal pPoNumber As String, ByVal pPiNumber As String) As Boolean
        Try
            Dim vpDs14StockIncoming As New DataSet
            m14StockIncomingPoPiNumber_Exist = False

            vpDs14StockIncoming = cls00Connection.getDataSet("select a.PoNumber, b.ProformalInvoice from m14supplierconfirmdet A left outer join m14supplierconfirm B on a.ConfirmationNo = b.ConfirmationNo where (A.PoNumber = '" & pPoNumber & "' or B.ProformalInvoice = '" & pPiNumber & "')")
            If vpDs14StockIncoming.Tables(0).Rows.Count > 0 Then
                m14StockIncomingPoPiNumber_Exist = True
            End If
            vpDs14StockIncoming.Clear()
            vpDs14StockIncoming.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14StockIncomingPoPiNumber_Exist> " & ex.Message)
            m14StockIncomingPoPiNumber_Exist = False
        End Try
    End Function

    Public Function m14StockIncPoNoStkID_Exist(ByVal pPoNumber As String, ByVal pStockID As String) As String
        m14StockIncPoNoStkID_Exist = ""
        Try
            Using vpDs14StockIncoming = cls00Connection.getDataSet("select A.DocRef from m14StockIncomingDet A left outer join m14StockIncoming B on a.DocRef = b.DocRef where B.ST<>'V' and A.PoNumber = '" & pPoNumber & "' and A.StockID='" & pStockID & "'")
                If vpDs14StockIncoming.Tables(0).Rows.Count > 0 Then
                    m14StockIncPoNoStkID_Exist = GetDsValue(vpDs14StockIncoming, "DocRef")
                End If
            End Using
        Catch ex As Exception
            MsgBox("<z14Stock.m14StockIncomingPoNumber_Exist> " & ex.Message)
        End Try
    End Function

    Public Function m14StockIDExist(ByVal pStockID As String) As Boolean
        Dim vDsStock As New DataSet
        m14StockIDExist = False

        Try
            vDsStock = cls00Connection.getDataSet("select * from m14Stock where StockID = '" & pStockID & "'")
            If vDsStock.Tables(0).Rows.Count > 0 Then
                m14StockIDExist = True
                Exit Function
            End If

            vDsStock = cls00Connection.getDataSet("select * from m14VendPartNo where StockID = '" & pStockID & "'")
            If vDsStock.Tables(0).Rows.Count > 0 Then
                m14StockIDExist = True
            End If

        Catch ex As Exception
            MsgBox("<z14Stock.m14StockIDExist> " & ex.Message)
            m14StockIDExist = False
        Finally
            vDsStock.Clear()
            vDsStock.Dispose()
        End Try
    End Function

    Public Function m14VendPartNoExist(ByVal pPartNo As String) As Boolean
        Try
            Dim vpDs14VenPartNo As New DataSet
            m14VendPartNoExist = False

            vpDs14VenPartNo = cls00Connection.getDataSet("select * from m14VendPartNo where PartNo = '" & pPartNo & "'")
            If vpDs14VenPartNo.Tables(0).Rows.Count > 0 Then
                m14VendPartNoExist = True
            End If
            vpDs14VenPartNo.Clear()
            vpDs14VenPartNo.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14VendPartNoExist> " & ex.Message)
            m14VendPartNoExist = False
        End Try
    End Function

    Public Function m14Stock_Descrip1(ByVal pStockID As String, Optional ByVal pLen As Integer = 0) As String
        m14Stock_Descrip1 = ""
        Try
            Dim vSql As String
            Dim vDsTemp As New DataSet

            vSql = "SELECT DESCRIP1 FROM M14STOCK WHERE StockID = N'" & cls00Regional.String_Filter(pStockID) & "'"
            vDsTemp = cls00Connection.getDataSet(vSql)

            If RowCount(vDsTemp) <= 0 Then
                m14Stock_Descrip1 = ""
            ElseIf pLen = 0 Then
                m14Stock_Descrip1 = GetDsValue(vDsTemp, "Descrip1")
            Else
                m14Stock_Descrip1 = Left(GetDsValue(vDsTemp, "Descrip1"), pLen)
            End If

            vDsTemp.Clear() : vDsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14Stock_Descrip1> " & ex.Message)
        End Try
    End Function

    Public Function m14Stock_Descrip2(ByVal pStockID As String, Optional ByVal pLen As Integer = 0) As String
        m14Stock_Descrip2 = ""
        Try
            Dim vSql As String
            Dim vDsTemp As New DataSet

            vSql = "SELECT DESCRIP2 FROM M14STOCK WHERE StockID = N'" & cls00Regional.String_Filter(pStockID) & "'"
            vDsTemp = cls00Connection.getDataSet(vSql)

            If RowCount(vDsTemp) <= 0 Then
                m14Stock_Descrip2 = ""
            ElseIf pLen = 0 Then
                m14Stock_Descrip2 = GetDsValue(vDsTemp, "Descrip2")
            Else
                m14Stock_Descrip2 = Left(GetDsValue(vDsTemp, "Descrip2"), pLen)
            End If

            vDsTemp.Clear() : vDsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14Stock_Descrip2> " & ex.Message)
        End Try
    End Function

    Public Function m14Stock_UnitMs(ByVal pStockID As String) As String
        m14Stock_UnitMs = ""
        Try
            Dim vDsTemp As New DataSet
            vDsTemp = cls00Connection.getDataSet("SELECT UnitMs FROM M14STOCK WHERE StockID = N'" & cls00Regional.String_Filter(pStockID) & "'")
            If RowCount(vDsTemp) <= 0 Then
                If vpMod3404 AndAlso Trim(vpMainCompNo) <> "" Then
                    Dim strMainCompConn As String = cls00Connection.setConnStrReturn("", vpMainCompNo)
                    vDsTemp = cls00Connection.getDataSet("SELECT UnitMs FROM M14STOCK WHERE StockID = N'" & cls00Regional.String_Filter(pStockID) & "'", strMainCompConn)

                    If RowCount(vDsTemp) > 0 Then
                        m14Stock_UnitMs = GetDsValue(vDsTemp, "UnitMs")
                    End If
                End If
            Else
                m14Stock_UnitMs = GetDsValue(vDsTemp, "UnitMs")
            End If
            vDsTemp.Clear()
            vDsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14Stock_UnitMs> " & ex.Message)
        End Try
    End Function

    Public Function m14Stock_QtyPerCarton(ByVal pStockID As String) As String
        m14Stock_QtyPerCarton = ""
        Try
            Dim vDsTemp As New DataSet
            vDsTemp = cls00Connection.getDataSet("SELECT QtyPerCarton FROM M14STOCK WHERE StockID = N'" & cls00Regional.String_Filter(pStockID) & "'")
            If RowCount(vDsTemp) <= 0 Then
                m14Stock_QtyPerCarton = ""
            Else
                m14Stock_QtyPerCarton = GetDsValue(vDsTemp, "QtyPerCarton")
            End If
            vDsTemp.Clear()
            vDsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14Stock_QtyOfCarton> " & ex.Message)
        End Try
    End Function

    Public Sub m14Stock_BkOrder_Recal(ByVal pStockID As String)
        Try
            Dim vSql As String
            Dim LAsqlCon As New DataSet

            'Recalculate ON ORDER
            If vppOpenSOonBkOrderExclude Then
                vSql = "UPDATE m14Stock SET BkOrder = (SELECT SUM(ISNULL(m02SOdet.QuantityOrder,0)-ISNULL(m02SOdet.QuantityBill,0)) FROM " &
               "m02SO,m02SOdet WHERE m02SO.SONumber=m02SOdet.SONumber AND " &
               "m02SO.PostStatus='P' AND (m02SO.CloseStatus IS NULL OR m02SO.CloseStatus='O' OR m02SO.CloseStatus='') " &
               "AND m02SOdet.SubCode IN ('STCK'" & IIf(vppBkOrderIncludeSTID, ",'STID'", "") & ",'EATS') " &
               "AND m02SOdet.RefType=m14Stock.StockID) " &
               "WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' "
            Else
                vSql = "UPDATE m14Stock SET BkOrder = (SELECT SUM(ISNULL(m02SOdet.QuantityOrder,0)-ISNULL(m02SOdet.QuantityBill,0)) FROM " &
               "m02SO,m02SOdet WHERE m02SO.SONumber=m02SOdet.SONumber AND " &
               "(m02SO.PostStatus='P' or m02SO.PostStatus='O' or isnull(m02SO.PostStatus,'')='' ) AND (m02SO.CloseStatus IS NULL OR m02SO.CloseStatus='O' OR m02SO.CloseStatus='') " &
               "AND m02SOdet.SubCode IN ('STCK'" & IIf(vppBkOrderIncludeSTID, ",'STID'", "") & ",'EATS') " &
               "AND m02SOdet.RefType=m14Stock.StockID) " &
               "WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' "
            End If

            cls00Connection.UpdateData(vSql)
            vSql = "UPDATE m14Stock SET BkOrder = 0 " &
                "WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND BkOrder IS NULL "
            cls00Connection.UpdateData(vSql)
            Call m14StockKitting_BkOrder_Recal(pStockID)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub m14Stock_BkOrder_Recal_UsingSO(ByVal pSONumber As String)
        Try
            Dim vSql As String
            'Recalculate ON ORDER
            If vppOpenSOonBkOrderExclude Then
                vSql = "UPDATE m14Stock SET BkOrder = B.BKOrder
                        from (SELECT RefType, SUM(ISNULL(m02SOdet.QuantityOrder, 0) - ISNULL(m02SOdet.QuantityBill, 0)) BKOrder 
                            FROM m02SO Inner Join m02SOdet on m02SO.SONumber = m02SOdet.SONumber
	                        Where m02SO.PostStatus = 'P'
	                        AND (m02SO.CloseStatus IS NULL OR m02SO.CloseStatus = 'O' OR m02SO.CloseStatus = '')
	                        AND m02SOdet.SubCode IN ('STCK'" & IIf(vppBkOrderIncludeSTID, ",'STID'", "") & IIf(vppUpdateSellingPriceIncludeSTID, ",'STID'", "") & ", 'EATS')
	                        GROUP BY m02SoDet.RefType) B
                        WHERE StockID = b.RefType"
            Else
                vSql = "UPDATE m14Stock SET BkOrder = B.BKOrder
                    from (SELECT RefType, SUM(ISNULL(m02SOdet.QuantityOrder, 0) - ISNULL(m02SOdet.QuantityBill, 0)) BKOrder 
	                    FROM m02SO inner join m02SOdet on m02SO.SONumber = m02SOdet.SONumber
	                    where (m02SO.PostStatus='P' or m02SO.PostStatus='O' or isnull(m02SO.PostStatus,'')='' )
	                    AND (m02SO.CloseStatus IS NULL OR m02SO.CloseStatus = 'O' OR m02SO.CloseStatus = '')
	                    AND m02SOdet.SubCode IN ('STCK'" & IIf(vppBkOrderIncludeSTID, ",'STID'", "") & IIf(vppUpdateSellingPriceIncludeSTID, ",'STID'", "") & ", 'EATS')
	                    And m02So.SoNumber <> '" & pSONumber & "'
	                    GROUP BY m02SoDet.RefType) B
                    WHERE StockID = b.RefType"
            End If
            cls00Connection.UpdateData(vSql)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    Public Sub m14StockKitting_BkOrder_Recal(ByVal pStockID As String)
        Try
            Dim vSql As String
            'Recalculate kitting item ON ORDER stockid is kitting
            vSql = "update m14Stock SET BkOrder = (kit.DeductQty*kit.BKORDER) from 
                    (select kitting.KittingID, kitting.DeductQty, m14stock.BKORDER 
                    from m14Kitting kitting left join m14stock m14stock on m14stock.STOCKID = kitting.StockID 
                    where m14stock.ISSTOCK <> 'Y' and kitting.StockID='" & cls00Regional.String_Filter(pStockID) & "') as kit where StockID = kit.KittingID"
            cls00Connection.UpdateData(vSql)
            ' stockid is kitting item
            vSql = "update m14Stock SET BkOrder = (kit.DeductQty*kit.BKORDER) from 
                    (select kitting.KittingID, kitting.DeductQty, m14stock.BKORDER 
                    from m14Kitting kitting left join m14stock m14stock on m14stock.STOCKID = kitting.StockID 
                    where m14stock.ISSTOCK <> 'Y' and kitting.KittingID='" & cls00Regional.String_Filter(pStockID) & "') as kit where StockID = kit.KittingID"
            cls00Connection.UpdateData(vSql)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Function m14Stock_Group_Exist(ByVal pGroup As String) As Boolean
        Try
            Dim vRsTemp As New DataSet

            vRsTemp = cls00Connection.getDataSet("SELECT StkGROUP FROM M14GROUP WHERE StkGROUP = N'" & cls00Regional.String_Filter(pGroup) & "'")
            If RowCount(vRsTemp) <= 0 Then
                m14Stock_Group_Exist = False
            Else
                m14Stock_Group_Exist = True
            End If
            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            m14Stock_Group_Exist = False
            MsgBox("<z14Stock.m14Stock_Group_Exist> " & ex.Message)
        End Try
    End Function

    Public Function m14Stock_Category_Exist(ByVal pCategory As String) As Boolean
        Try
            Dim vRsTemp As New DataSet

            vRsTemp = cls00Connection.getDataSet("SELECT * FROM m14Category WHERE Category = N'" & cls00Regional.String_Filter(pCategory) & "'")
            If RowCount(vRsTemp) <= 0 Then
                m14Stock_Category_Exist = False
            Else
                m14Stock_Category_Exist = True
            End If
            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            m14Stock_Category_Exist = False
            MsgBox("<z14Stock.m14Stock_Group_Exist> " & ex.Message)
        End Try
    End Function

    Public Function m14Model_StkGroup(ByVal pBrand As String, ByVal pModel As String) As String
        Try
            Dim vSql As String
            Dim vRsTemp As New DataSet

            vSql = "SELECT StkGroup FROM m14Model WHERE Brand = N'" & cls00Regional.String_Filter(pBrand) & "' " &
                "AND Model = '" & cls00Regional.String_Filter(pModel) & "' "
            vRsTemp = cls00Connection.getDataSet(vSql)

            If RowCount(vRsTemp) <= 0 Then
                m14Model_StkGroup = ""
            Else
                m14Model_StkGroup = GetDsValue(vRsTemp, "StkGroup")
            End If
            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            m14Model_StkGroup = ""
            MsgBox("<z14Stock.m14Model_StkGroup> " & ex.Message)
        End Try
    End Function

    Public Function m14Model_Class(ByVal pBrand As String, ByVal pModel As String) As String
        Try
            Dim vSql As String
            Dim vRsTemp As New DataSet

            vSql = "SELECT Class FROM m14Model WHERE Brand = N'" & cls00Regional.String_Filter(pBrand) & "' " &
                "AND Model = '" & cls00Regional.String_Filter(pModel) & "' "
            vRsTemp = cls00Connection.getDataSet(vSql)

            If RowCount(vRsTemp) <= 0 Then
                m14Model_Class = ""
            Else
                m14Model_Class = GetDsValue(vRsTemp, "Class")
            End If
            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            m14Model_Class = ""
            MsgBox("<z14Stock.m14Model_Class> " & ex.Message)
        End Try
    End Function

    Public Function m14Stock_Brand_Exist(ByVal pBrand As String) As Boolean
        Try
            Dim vRsTemp As New DataSet
            vRsTemp = cls00Connection.getDataSet("SELECT Brand FROM M14BRAND WHERE BRAND = N'" & cls00Regional.String_Filter(pBrand) & "'")
            If RowCount(vRsTemp) <= 0 Then
                m14Stock_Brand_Exist = False
            Else
                m14Stock_Brand_Exist = True
            End If
            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            m14Stock_Brand_Exist = False
            MsgBox("<z14Stock.m14Stock_Brand_Exist> " & ex.Message)
        End Try
    End Function
    ' Check Stock Onhand in one location from Transaction
    Public Function m14StockOnhand_Check_Trans(ByVal pStockID As String, ByVal pLocation As String,
                                         ByVal pStkLoca As String) As Boolean
        Try
            Dim vRsTemp As New DataSet
            m14StockOnhand_Check_Trans = False

            vRsTemp = cls00Connection.getDataSet("SELECT * FROM m14StockOnhand WHERE StockID = N'" & cls00Regional.String_Filter(pStockID) & "' " &
                "AND Location=N'" & cls00Regional.String_Filter(pLocation) & "' AND StkLoca=N'" & cls00Regional.String_Filter(pStkLoca) & "' ")

            If RowCount(vRsTemp) <= 0 Then Exit Function
            If Not IsDate(GetDsValue(vRsTemp, "DateDiff")) Then Exit Function
            If Val(GetDsValue(vRsTemp, "OnHand")) = Val(GetDsValue(vRsTemp, "QtyDiff")) + m14StockTrans_TotalQty(GetDsValue(vRsTemp, "stockid"), GetDsValue(vRsTemp, "Location"), GetDsValue(vRsTemp, "stkloca"), GetDsValue(vRsTemp, "DateDiff")) Then
                m14StockOnhand_Check_Trans = True
            End If

            vRsTemp.Clear()
            vRsTemp.Dispose()

        Catch ex As Exception
            m14StockOnhand_Check_Trans = False
            MsgBox("<z14Stock.m14StockOnhand_Check_Trans> " & ex.Message)
        End Try
    End Function
    ' Sum of QtyIn-QtyOut for one stock location, from a date Greater
    Public Function m14StockTrans_TotalQty(ByVal pStockID As String, ByVal pLocation As String,
                                           ByVal pStkLoca As String, Optional ByVal pDate_Greater As String = "") As Double
        Try
            Dim vRsTemp As New DataSet, vSql As String

            cls00Connection.UpdateData("UPDATE m14StockTrans SET QtyIn = 0 WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND QtyIn IS NULL " &
                            " AND Location = '" & cls00Regional.String_Filter(pLocation) & "' AND StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' ")


            cls00Connection.UpdateData("UPDATE m14StockTrans SET QtyOut = 0 WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND QtyOut IS NULL " &
                            " AND Location = '" & cls00Regional.String_Filter(pLocation) & "' AND StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' ")

            m14StockTrans_TotalQty = 0
            vSql = "SELECT SUM(QtyIn)-SUM(QtyOut) as TotalQty FROM m14StockTrans WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' " &
                " AND Location = '" & cls00Regional.String_Filter(pLocation) & "' AND StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' "
            If IsDate(pDate_Greater) Then vSql = vSql & " AND TrDate > CONVERT(DateTime,'" & pDate_Greater & "',103) "

            vRsTemp = cls00Connection.getDataSet(vSql)

            If RowCount(vRsTemp) > 0 Then
                m14StockTrans_TotalQty = Val(GetDsValue(vRsTemp, "TotalQty"))
            End If

            vRsTemp.Clear()
            vRsTemp.Dispose()

        Catch ex As Exception
            m14StockTrans_TotalQty = 0
            MsgBox("<z14Stock.m14StockOnhand_Check_Trans> " & ex.Message)
        End Try
    End Function

    Public Function m14Stock_Location_Exist(ByVal pLocation As String) As Boolean
        Try
            Dim vRsTemp As New DataSet
            vRsTemp = cls00Connection.getDataSet("SELECT LOCATION FROM M14LOCATION WHERE LOCATION = '" & cls00Regional.String_Filter(pLocation) & "'")
            If RowCount(vRsTemp) <= 0 Then
                m14Stock_Location_Exist = False
            Else
                m14Stock_Location_Exist = True
            End If
            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            m14Stock_Location_Exist = False
            MsgBox("<z14Stock.m14Stock_Location_Exist> " & ex.Message)
        End Try
    End Function

    Public Function m14StockOnhand_Exist(ByVal pStockID As String, ByVal pLocation As String,
                                     ByVal pStkLoca As String) As Boolean
        Try
            Dim vRsTemp As New DataSet
            vRsTemp = cls00Connection.getDataSet("SELECT * FROM m14StockOnhand WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' " &
                "AND Location='" & cls00Regional.String_Filter(pLocation) & "' AND StkLoca='" & cls00Regional.String_Filter(pStkLoca) & "' ")
            If RowCount(vRsTemp) <= 0 Then
                m14StockOnhand_Exist = False
            Else
                m14StockOnhand_Exist = True
            End If
            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            m14StockOnhand_Exist = False
            MsgBox("<z14Stock.m14StockOnhand_Exist> " & ex.Message)
        End Try
    End Function

    Public Function m14Stock_AvgCost(ByVal pStockID As String) As Double
        Try
            Dim HasRecord As Boolean = False
            m14Stock_AvgCost = m14Stock_AvgCost(pStockID, vpConnStr, HasRecord)
            If Not HasRecord Then
                If vpMod3404 AndAlso Trim(vpMainCompNo) <> "" Then
                    Dim strMainCompConn As String = cls00Connection.setConnStrReturn("", vpMainCompNo)
                    m14Stock_AvgCost = m14Stock_AvgCost(pStockID, strMainCompConn, HasRecord)
                End If
            End If
        Catch ex As Exception
            m14Stock_AvgCost = False
            Throw ex
        End Try
    End Function

    Private Function m14Stock_AvgCost(ByVal pStockID As String, ByVal pConnstr As String, ByRef pHasRecord As Boolean) As Double
        Try
            m14Stock_AvgCost = 0
            Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT AVGCOST, KittingYN FROM M14STOCK WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "'", pConnstr)
            If RowCount(dsTmp) > 0 Then
                If GetDsValue(dsTmp, "KittingYN") = "Y" Then
                    dsTmp.Clear()
                    dsTmp = cls00Connection.getDataSet("SELECT SUM(A.DEDUCTQTY*B.AvgCost) As AvgCost FROM m14Kitting A INNER JOIN m14Stock B ON A.KittingID=B.StockID " &
                                                       "WHERE A.StockID = '" & cls00Regional.String_Filter(pStockID) & "'", pConnstr)
                    m14Stock_AvgCost = Val(GetDsValue(dsTmp, "avgcost"))
                Else
                    m14Stock_AvgCost = Val(GetDsValue(dsTmp, "avgcost"))
                End If
                pHasRecord = True
            Else
                pHasRecord = False
            End If
            dsTmp.Clear()
            dsTmp.Dispose()
        Catch ex As Exception
            m14Stock_AvgCost = False
            Throw ex
        End Try
    End Function

    Public Function m14Stock_AvgCostForSales(ByVal pStockID As String, ByVal pSalesDate As String) As Double
        Dim avgCost As Decimal = m14Stock_AvgCost(pStockID)
        If avgCost = 0 AndAlso vppDefaultLastTransNot0CostFor0Sales AndAlso IsDate(pSalesDate) AndAlso cls00Common.pGetFiledValue("m14Stock", "ManualSlsCost", "StockID", pStockID, vpConnStr) <> "Y" Then
            Using dsCost As DataSet = cls00Connection.getDataSet("SELECT TOP 1 UAvgCost FROM m14StockTrans WHERE StockID='" & cls00Regional.String_Filter(pStockID) & "' And UAvgCost<>0 And TRDATE<=CONVERT(DATETIME,'" & pSalesDate & "',103)")
                If RowCount(dsCost) > 0 Then
                    avgCost = Val(GetDsValue(dsCost, "UAvgCost"))
                End If
            End Using
        End If

        Return avgCost
    End Function

    Public Function m14Stock_ManualSlsCost(ByVal pStockID As String) As String
        Try
            m14Stock_ManualSlsCost = ""
            Dim vRsTemp As New DataSet

            vRsTemp = cls00Connection.getDataSet("SELECT ManualSlsCost FROM M14STOCK WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "'")
            If RowCount(vRsTemp) <= 0 Then
                If vpMod3404 AndAlso Trim(vpMainCompNo) <> "" Then
                    Dim strMainCompConn As String = cls00Connection.setConnStrReturn("", vpMainCompNo)
                    vRsTemp = cls00Connection.getDataSet("SELECT ManualSlsCost FROM M14STOCK WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "'", strMainCompConn)

                    If RowCount(vRsTemp) > 0 Then
                        m14Stock_ManualSlsCost = GetDsValue(vRsTemp, "ManualSlsCost")
                    End If
                End If
            Else
                m14Stock_ManualSlsCost = GetDsValue(vRsTemp, "ManualSlsCost")
            End If
            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            m14Stock_ManualSlsCost = ""
            MsgBox("<z14Stock.m14Stock_ManualSlsCost> " & ex.Message)
        End Try
    End Function

    Public Function m14Stock_uAvgCost_noACM(ByVal pStockID As String) As Double
        Try
            Dim vRsTemp As New DataSet
            vRsTemp = cls00Connection.getDataSet("SELECT AVGCOST_NOACM FROM M14STOCK WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "'")
            If RowCount(vRsTemp) <= 0 Then
                m14Stock_uAvgCost_noACM = 0
            Else
                m14Stock_uAvgCost_noACM = Val(GetDsValue(vRsTemp, "AVGCOST_NOACM"))
            End If
            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            m14Stock_uAvgCost_noACM = 0
            MsgBox("<z14Stock.m14Stock_uAvgCost_noACM> " & ex.Message)
        End Try
    End Function

    Public Function m14StockOnhand_Onhand_Recal(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String) As Boolean
        Try
            m14StockOnhand_Onhand_Recal = False

            'Dim checkstkUpdate As DataSet = cls00Connection.getDataSet("Select * From m14Stock where StkUpdate = 'N' and stockID = '" & cls00Regional.String_Filter(pStockID) & "'")
            'If RowCount(checkstkUpdate) > 0 Then Exit Function

            Dim vRsTemp As New DataSet, pDate As String
            Dim LScon As String
            LScon = " AND StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                            "Location = '" & cls00Regional.String_Filter(pLocation) & "' AND " &
                            "StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' "

            'Update SysIsNull to '', for system created stock, the value will be null
            cls00Connection.UpdateData("UPDATE m14StockOnHand SET SysIsNull = '' WHERE 1=1 " & LScon)

            vRsTemp = cls00Connection.getDataSet("SELECT DateDiff FROM m14StockOnHand WHERE 1=1 " & LScon)
            pDate = ""
            If RowCount(vRsTemp) > 0 Then pDate = GetDsValue(vRsTemp, "DateDiff")
            If Not IsDate(pDate) Then Exit Function

            m14StockOnHand_RecalAllQty(pStockID, pLocation, pStkLoca)

            Dim LSqty As String
            LSqty = "isnull(QtyGRN,0)+isnull(QtyGTN,0)+isnull(QtyGTNmatrix,0)+isnull(QtyInOut,0)+isnull(QtyStockAdjust,0)+isnull(QtyPayable,0)-isnull(QtySales,0)-isnull(QtyPOS,0)+isnull(QtyDiff,0)-isnull(QtyZWWO,0)"

            'Update OnHand and Set return value to TRUE if value changed
            Dim EFR As Integer = 0
            cls00Connection.UpdateData("UPDATE m14StockOnHand SET OnHand = " & LSqty & " WHERE 1=1 " & LScon, EFR)
            If EFR > 0 Then
                m14StockOnhand_Onhand_Recal = True
            End If

            Dim Rstemp As New DataSet
            Rstemp = cls00Connection.getDataSet(" select chkAutoDeleteLocation from m14location where location='" & cls00Regional.String_Filter(pLocation) & "'")
            If RowCount(Rstemp) > 0 Then
                If DBNull2False(Rstemp.Tables(0).Rows(0)!chkAutoDeleteLocation) <> True Then
                    'DELETE System Generated Data, On Hand = 0, By the Stock ID
                    cls00Connection.UpdateData("DELETE FROM m14StockOnHand WHERE SysIsNull IS NULL AND OnHand=0 " & LScon)
                End If
            End If
            Rstemp.Clear()
            Rstemp.Dispose()

            Call cls14Stock.m14Stock_Onhand(pStockID)
            Call cls14Stock.recalculate_costvalue(pStockID)

        Catch ex As Exception
            m14StockOnhand_Onhand_Recal = False
            Throw New Exception("<z14Stock.m14StockOnhand_Onhand_Recal> " & pStockID & " - " & pLocation & " - " & pStkLoca & ex.Message)
        End Try
    End Function
    Private Function StockOnHandRecalCTE() As String
        Return "with GRN as  (
	                        select m14GRNDet.STOCKID, m14GRNDet.LOCATION, m14GRNDet.STKLOCA,
		                           sum(m14GRNDet.QTYIN) QTYIN from m14GRNDet inner join m14GRN 
	                        on m14GRNDet.GRNOTE = m14GRN.GRNOTE 
	                        left join m14StockOnHand on m14GRNDet.STOCKID = m14StockOnHand.STOCKID and 
	                        m14GRNDet.LOCATION = m14StockOnHand.LOCATION and  m14GRNDet.STKLOCA = m14StockOnHand.STKLOCA
	                        where m14GRN.STATUS = 'P' and m14GRN.GRDATE > isnull(m14StockOnHand.DateDiff,'')
	                        group by  m14GRNDet.STOCKID, m14GRNDet.LOCATION, m14GRNDet.STKLOCA  ) ,
                         GTNOut  as (
	                        select m14GTNDet.STOCKID, m14GTNDet.LOCATION, m14GTNDet.STKLOCA,
		                           sum(m14GTNDet.QTY*-1) QTYGTOut from m14GTNDet inner join m14GTN 
	                        on m14GTNDet.GTNOTE = m14GTN.GTNOTE 
	                        left join m14StockOnHand on m14GTNDet.STOCKID = m14StockOnHand.STOCKID and 
	                        m14GTNDet.LOCATION = m14StockOnHand.LOCATION and  m14GTNDet.STKLOCA = m14StockOnHand.STKLOCA
	                        where m14GTN.STATUS = 'P' and m14GTN.GTDATE > isnull(m14StockOnHand.DateDiff,'')
	                        group by  m14GTNDet.STOCKID, m14GTNDet.LOCATION, m14GTNDet.STKLOCA ), 
                         GTNIn  as (
	                        select m14GTNDet.STOCKID, m14GTNDet.LOCATION2, m14GTNDet.STKLOCA2,
		                           sum(m14GTNDet.QTY) QTYGTIn from m14GTNDet inner join m14GTN 
	                        on m14GTNDet.GTNOTE = m14GTN.GTNOTE 
	                        left join m14StockOnHand on m14GTNDet.STOCKID = m14StockOnHand.STOCKID and 
	                        m14GTNDet.LOCATION2 = m14StockOnHand.LOCATION and  m14GTNDet.STKLOCA2 = m14StockOnHand.STKLOCA
	                        where m14GTN.STATUS = 'P' and m14GTN.GTDATE > isnull(m14StockOnHand.DateDiff,'')
	                        group by  m14GTNDet.STOCKID, m14GTNDet.LOCATION2, m14GTNDet.STKLOCA2 ) ,
                        GTNMatrix  as (
	                        select SUM(isnull(m14StockTrans.QtyIn,0))-SUM(isnull(m14StockTrans.QtyOut,0)) as QtyGtnMatrix,m14StockTrans.StockID,
	                        m14StockTrans.Location,m14StockTrans.StkLoca from m14StockTrans 
	                        left join m14StockOnHand on m14StockTrans.STOCKID = m14StockOnHand.STOCKID and 
	                        m14StockTrans.LOCATION = m14StockOnHand.LOCATION and  m14StockTrans.STKLOCA = m14StockOnHand.STKLOCA
	                        where m14StockTrans.TrType = 'GTMA' 
	                        group by  m14StockTrans.STOCKID, m14StockTrans.LOCATION, m14StockTrans.STKLOCA ) ,
                         DInOut as (
                          select m14StockTrans.STOCKID, m14StockTrans.LOCATION, m14StockTrans.STKLOCA,
                          sum(m14StockTrans.QtyIn -m14StockTrans.QTYOUT) QtyDInOut 
                          from m14StockTrans left join m14StockOnHand on m14StockTrans.STOCKID = m14StockOnHand.STOCKID and 
	                        m14StockTrans.LOCATION = m14StockOnHand.LOCATION and  m14StockTrans.STKLOCA = m14StockOnHand.STKLOCA
	                        where  m14StockTrans.TRDATE > isnull(m14StockOnHand.DateDiff,'')
	                        AND (m14StockTrans.TrType='CLDS' OR m14StockTrans.TrType='DIIN' OR m14StockTrans.TrType='DIOT' OR m14StockTrans.TrType='TRIN' 
		                        OR m14StockTrans.TrType='TROT' OR m14StockTrans.TrType='ASBL' OR m14StockTrans.TrType='DIAS' OR (m14StockTrans.TrType='ARIN' AND m14StockTrans.SubTrType='KIT') 
		                        OR (m14StockTrans.TrType='ZPOS' AND m14StockTrans.SubTrType='KIT')) 
	                        group by  m14StockTrans.STOCKID, m14StockTrans.LOCATION, m14StockTrans.STKLOCA ),
                          DStkAdjust as(
                              select m14StockAdjustdet.StockID,m14StockAdjustdet.Location,m14StockAdjustdet.StkLoca,
                              SUM(m14StockAdjustdet.VarQty) as QtyStkAdjust
                              from m14StockAdjustdet inner join m14StockAdjust on m14StockAdjustdet.AdjustNo = m14StockAdjust.AdjustNo
                              left join m14StockOnhand on m14StockAdjustdet.STOCKID = m14StockOnHand.STOCKID and 
	                            m14StockAdjustdet.LOCATION = m14StockOnHand.LOCATION and  m14StockAdjustdet.STKLOCA = m14StockOnHand.STKLOCA
                              where m14StockAdjust.Status='P' and m14StockAdjust.AdjustDate > isnull(m14StockOnHand.DateDiff,'')
                              group by  m14StockAdjustdet.STOCKID, m14StockAdjustdet.LOCATION, m14StockAdjustdet.STKLOCA 
                              ),
                          DPayable as(
                              select SUM(m02PayableDet.Quantity) as QtyPayable,m02PayableDet.RefType,m02PayableDet.CostCode,m02PayableDet.ItemCode
                              from m02PayableDet inner join m02payable on m02PayableDet.VoucherNumber=m02Payable.VoucherNumber 
                              left join m14StockOnhand on m02PayableDet.RefType = m14StockOnHand.STOCKID and 
	                            m02PayableDet.CostCode = m14StockOnHand.LOCATION and  m02PayableDet.ItemCode = m14StockOnHand.STKLOCA
	                            where m02PayableDet.SubCode = 'STCK' and m02payable.PostStatus='P' AND (m02payable.Project IS NULL OR m02payable.Project='')
	                            AND m02Payable.SalesDate > isnull(m14StockOnHand.DateDiff,'')
	                            GROUP BY m02PayableDet.RefType,m02PayableDet.CostCode,m02PayableDet.ItemCode 
                              ),
                          DQtyPos as (
                              select SUM(m02POSSalesDet.Quantity) as QtyPOS, m02POSSalesDet.RefType,m02POSSales.Location
                              FROM m02POSSalesDet inner join m02POSSales on m02POSSalesDet.SalesNo=m02POSSales.SalesNo
                              left join m14StockOnhand on m02POSSalesDet.RefType = m14StockOnHand.STOCKID and 
	                            m02POSSales.Location = m14StockOnHand.LOCATION and m02POSSales.Location = m14StockOnHand.STKLOCA
	                            where m02POSSales.Status='P' AND m02POSSales.Type='SL' AND m02POSSales.SalesDate > isnull(m14StockOnHand.DateDiff,'') AND m02POSSalesDet.SubCode = 'STCK'
	                            group by m02POSSalesDet.RefType,m02POSSales.Location
                              ),
                          DVehLabourPart as (
                              select SUM(m19VehLabourPart.Quantity) as QtyZWWOVehLabourPart, m19VehLabourPart.Reference, m19VehLabourPart.Location, m19VehLabourPart.StkLoca
                              FROM m19VehLabourPart left join m14StockOnhand on m19VehLabourPart.Reference = m14StockOnHand.STOCKID and 
	                            m19VehLabourPart.Location = m14StockOnHand.LOCATION and m19VehLabourPart.StkLoca = m14StockOnHand.STKLOCA
	                            where m19VehLabourPart.Status='P' AND m19VehLabourPart.Type='STCK' AND ((m19VehLabourPart.ActionDate > isnull(m14StockOnHand.DateDiff,'') AND m19VehLabourPart.UpdateReverseDate is null) 
	                            OR  (m19VehLabourPart.UpdateReverseDate > isnull(m14StockOnHand.DateDiff,'') and m19VehLabourPart.UpdateReverseDate is not null))
	                            group by m19VehLabourPart.Reference, m19VehLabourPart.Location, m19VehLabourPart.StkLoca
                              ),
                          DJobSheet as (
                              SELECT SUM(m09JobSheetDet.Qty) as QtyZWWOJobSheet,m09JobSheetDet.Reference, m09JobSheetDet.Location, m09JobSheetDet.StkLoca
                              FROM m09JobSheetDet left join m14StockOnhand on m09JobSheetDet.Reference = m14StockOnHand.STOCKID and 
	                            m09JobSheetDet.Location = m14StockOnHand.LOCATION and m09JobSheetDet.StkLoca = m14StockOnHand.STKLOCA
	                            where m09JobSheetDet.Status='P' AND m09JobSheetDet.SubCode='STCK'
	                            group by m09JobSheetDet.Reference, m09JobSheetDet.Location, m09JobSheetDet.StkLoca
                              ),
                          DDetWHLoca as (
                              SELECT SUM(m02SalesDetWhLoca.QtyWHLoca) as QtySalesWHLoca,m02SalesDetWhLoca.StockID,m02SalesDetWhLoca.Location,m02SalesDetWhLoca.StkLoca
                              FROM m02SalesDetWhLoca inner join m02SalesDet on m02SalesDetWhLoca.RefSQLID=m02SalesDet.Code 
                              inner join m02Sales on m02SalesDet.VoucherNumber=m02Sales.VoucherNumber 
                               left join m14StockOnhand on m02SalesDetWhLoca.StockID = m14StockOnHand.STOCKID and 
	                            m02SalesDetWhLoca.Location = m14StockOnHand.LOCATION and m02SalesDetWhLoca.StkLoca = m14StockOnHand.STKLOCA
	                            where m02Sales.PostStatus='P' and m02Sales.SalesDate > isnull(m14StockOnHand.DateDiff,'')
	                            group by m02SalesDetWhLoca.StockID,m02SalesDetWhLoca.Location,m02SalesDetWhLoca.StkLoca
                              ),
                          DSls as (
                              SELECT SUM(m02SalesDet.Quantity) as QtySales, m02SalesDet.RefType,m02SalesDet.CostCode,m02SalesDet.ItemCode
                              FROM m02SalesDet inner join m02Sales on m02SalesDet.VoucherNumber=m02Sales.VoucherNumber
                               left join m14StockOnhand on m02SalesDet.RefType = m14StockOnHand.STOCKID and 
	                            m02SalesDet.CostCode = m14StockOnHand.LOCATION and m02SalesDet.ItemCode = m14StockOnHand.STKLOCA
	                            where m02Sales.PostStatus='P' and m02Sales.SalesDate > isnull(m14StockOnHand.DateDiff,'')
	                            and (m02SalesDet.SubCode='STCK' " & IIf(vppDeductStockBy.ToUpper = "SALESINVOICE", "OR A.SubCode = 'EATS'", "") & ") 
                                 group by m02SalesDet.RefType,m02SalesDet.CostCode,m02SalesDet.ItemCode) "
    End Function

    Private Function m14StockOnHand_RecalAllQty(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String) As Boolean
        Try
            Dim strSqlWith = StockOnHandRecalCTE()

            Dim strSqlUpdate = "from m14StockOnhand left join m02SalesDet on m02SalesDet.RefType = m14StockOnhand.STOCKID 
                            and m02SalesDet.CostCode = m14StockOnhand.LOCATION and m02SalesDet.ItemCode = m14StockOnhand.STKLOCA 
                            left join GRN on m14StockOnHand.StockID =  GRN.StockID and   m14StockOnhand.Location = GRN.Location and  m14StockOnhand.StkLoca = grn.StkLoca
                            left join GTNOut  on m14StockOnHand.StockID =  GTNOut.StockID and   m14StockOnhand.Location = GTNOut.Location and  m14StockOnhand.StkLoca = GTNOut.StkLoca
                            left join GTNIn  on m14StockOnHand.StockID =  GTNIn.StockID and   m14StockOnhand.Location = GTNIn.Location2 and  m14StockOnhand.StkLoca = GTNIn.StkLoca2
                            left join DInOut  on m14StockOnHand.StockID =  DInOut.StockID and   m14StockOnhand.Location = DInOut.Location and  m14StockOnhand.StkLoca = DInOut.StkLoca
                            left join GTNMatrix  on m14StockOnHand.StockID =  GTNMatrix.StockID and   m14StockOnhand.Location = GTNMatrix.Location and  m14StockOnhand.StkLoca = GTNMatrix.StkLoca
                            left join DStkAdjust  on m14StockOnHand.StockID =  DStkAdjust.StockID and   m14StockOnhand.Location = DStkAdjust.Location and  m14StockOnhand.StkLoca = DStkAdjust.StkLoca
                            left join DPayable  on m14StockOnHand.StockID =  DPayable.RefType and   m14StockOnhand.Location = DPayable.CostCode and  m14StockOnhand.StkLoca = DPayable.ItemCode
                            left join DQtyPos  on m14StockOnHand.StockID =  DQtyPos.RefType and   m14StockOnhand.Location = DQtyPos.Location and  m14StockOnhand.StkLoca = DQtyPos.Location
                            left join DVehLabourPart on m14StockOnHand.StockID =  DVehLabourPart.Reference and   m14StockOnhand.Location = DVehLabourPart.Location and  m14StockOnhand.StkLoca = DVehLabourPart.StkLoca
                            left join DJobSheet on m14StockOnHand.StockID =  DJobSheet.Reference and   m14StockOnhand.Location = DJobSheet.Location and  m14StockOnhand.StkLoca = DJobSheet.StkLoca
                            left join DDetWHLoca on m14StockOnHand.StockID =  DDetWHLoca.StockID and   m14StockOnhand.Location = DDetWHLoca.Location and  m14StockOnhand.StkLoca = DDetWHLoca.StkLoca
                            left join DSls on m14StockOnHand.StockID =  DSls.RefType and   m14StockOnhand.Location = DSls.CostCode and  m14StockOnhand.StkLoca = DSls.ItemCode
                            where m14StockOnhand.StockID='" & cls00Regional.String_Filter(pStockID) & "' and m14StockOnhand.Location='" & pLocation & "' and m14StockOnhand.StkLoca='" & pStkLoca & "' "

            Dim dsStkOnHand = cls00Connection.getDataSet("Select Code from m14StockOnHand where StockID='" & cls00Regional.String_Filter(pStockID) & "' and Location='" & pLocation & "' and StkLoca='" & pStkLoca & "' ")
            If RowCount(dsStkOnHand) > 0 Then
                strSqlUpdate = strSqlWith & "UPDATE m14StockOnHand
                                SET QtyGRN = ISNULL(GRN.QTYIN, 0),
                                    QtyGTN = ISNULL(GTNOut.QTYGTOut, 0) + ISNULL(GTNIn.QTYGTIn, 0),
                                    QtyGTNmatrix = ISNULL(GTNMatrix.QtyGtnMatrix, 0),
                                    QtyInOut = ISNULL(DInOut.QtyDInOut, 0),
                                    QtyStockAdjust = ISNULL(DStkAdjust.QtyStkAdjust, 0),
                                    QtySales = " & IIf(vppAutoDeductStock, "ISNULL(DDetWHLoca.QtySalesWHLoca, 0)", "ISNULL(DSls.QtySales, 0)") & ",
                                    QtyPayable = ISNULL(DPayable.QtyPayable, 0),
                                    QtyPOS = ISNULL(DQtyPos.QtyPOS, 0),
                                    QtyZWWO = ISNULL(DVehLabourPart.QtyZWWOVehLabourPart, 0) + ISNULL(DJobSheet.QtyZWWOJobSheet, 0) ,
                                    isActivate = 1 " & strSqlUpdate
            Else
                strSqlUpdate = strSqlWith & "INSERT INTO m14StockOnhand (Location, StkLoca, StockID, CostValue, DateA, QtyGRN, QtyGTN, QtyGTNmatrix, QtyInOut, QtyStockAdjust, QtySales, QtyPayable, QtyPOS, QtyZWWO)
                                  SELECT
                                    m02SalesDet.CostCode,
                                    m02SalesDet.ItemCode,
                                    m02SalesDet.RefType,
                                    0,
                                    GETDATE(),
                                    ISNULL(GRN.QTYIN, 0),
                                    ISNULL(GTNOut.QTYGTOut, 0) + ISNULL(GTNIn.QTYGTIn, 0),
                                    ISNULL(GTNMatrix.QtyGtnMatrix, 0),
                                    ISNULL(DInOut.QtyDInOut, 0),
                                    ISNULL(DStkAdjust.QtyStkAdjust, 0),
                                    " & IIf(vppAutoDeductStock, "ISNULL(DDetWHLoca.QtySalesWHLoca, 0)", "ISNULL(DSls.QtySales, 0)") & ",
                                    ISNULL(DPayable.QtyPayable, 0),
                                    ISNULL(DQtyPos.QtyPOS, 0),
                                    ISNULL(DVehLabourPart.QtyZWWOVehLabourPart, 0) + ISNULL(DJobSheet.QtyZWWOJobSheet, 0) " & strSqlUpdate
            End If
            cls00Connection.UpdateData(strSqlUpdate)
            'pCalcKitStockOnHand(pStockID, pLocation, pStkLoca)
            m14StockOnHand_RecalAllQty = True
        Catch ex As Exception
            m14StockOnHand_RecalAllQty = False
            Throw New Exception("<z14Stock.m14StockOnHand_RecalAllQty>")
        End Try
    End Function

    Private Function m14StockOnHand_RecalAllQty_QuickUpdate(ByVal pVoucherNumber As String) As Boolean
        Try
            Dim strSqlWith = StockOnHandRecalCTE()

            Dim strSqlUpdate = "from m14StockOnhand left join m02SalesDet on m02SalesDet.RefType = m14StockOnhand.STOCKID 
                            and m02SalesDet.CostCode = m14StockOnhand.LOCATION and m02SalesDet.ItemCode = m14StockOnhand.STKLOCA 
                            left join GRN on m14StockOnHand.StockID =  GRN.StockID and   m14StockOnhand.Location = GRN.Location and  m14StockOnhand.StkLoca = grn.StkLoca
                            left join GTNOut  on m14StockOnHand.StockID =  GTNOut.StockID and   m14StockOnhand.Location = GTNOut.Location and  m14StockOnhand.StkLoca = GTNOut.StkLoca
                            left join GTNIn  on m14StockOnHand.StockID =  GTNIn.StockID and   m14StockOnhand.Location = GTNIn.Location2 and  m14StockOnhand.StkLoca = GTNIn.StkLoca2
                            left join DInOut  on m14StockOnHand.StockID =  DInOut.StockID and   m14StockOnhand.Location = DInOut.Location and  m14StockOnhand.StkLoca = DInOut.StkLoca
                            left join GTNMatrix  on m14StockOnHand.StockID =  GTNMatrix.StockID and   m14StockOnhand.Location = GTNMatrix.Location and  m14StockOnhand.StkLoca = GTNMatrix.StkLoca
                            left join DStkAdjust  on m14StockOnHand.StockID =  DStkAdjust.StockID and   m14StockOnhand.Location = DStkAdjust.Location and  m14StockOnhand.StkLoca = DStkAdjust.StkLoca
                            left join DPayable  on m14StockOnHand.StockID =  DPayable.RefType and   m14StockOnhand.Location = DPayable.CostCode and  m14StockOnhand.StkLoca = DPayable.ItemCode
                            left join DQtyPos  on m14StockOnHand.StockID =  DQtyPos.RefType and   m14StockOnhand.Location = DQtyPos.Location and  m14StockOnhand.StkLoca = DQtyPos.Location
                            left join DVehLabourPart on m14StockOnHand.StockID =  DVehLabourPart.Reference and   m14StockOnhand.Location = DVehLabourPart.Location and  m14StockOnhand.StkLoca = DVehLabourPart.StkLoca
                            left join DJobSheet on m14StockOnHand.StockID =  DJobSheet.Reference and   m14StockOnhand.Location = DJobSheet.Location and  m14StockOnhand.StkLoca = DJobSheet.StkLoca
                            left join DDetWHLoca on m14StockOnHand.StockID =  DDetWHLoca.StockID and   m14StockOnhand.Location = DDetWHLoca.Location and  m14StockOnhand.StkLoca = DDetWHLoca.StkLoca
                            left join DSls on m14StockOnHand.StockID =  DSls.RefType and   m14StockOnhand.Location = DSls.CostCode and  m14StockOnhand.StkLoca = DSls.ItemCode
                            where m02SalesDet.VoucherNumber='" & pVoucherNumber & "' " & pQuickSelStk(pVoucherNumber, "m02SalesDet.")

            Dim dsStkOnHand = cls00Connection.getDataSet("Select A.Code from m14StockOnHand A Left join m02salesDet B On A.StockID=B.RefType and A.Location=B.CostCode and A.StkLoca=B.ItemCode where B.VoucherNumber='" & pVoucherNumber & "' ")
            If RowCount(dsStkOnHand) > 0 Then
                strSqlUpdate = strSqlWith & "UPDATE m14StockOnHand
                                SET QtyGRN = ISNULL(GRN.QTYIN, 0),
                                    QtyGTN = ISNULL(GTNOut.QTYGTOut, 0) + ISNULL(GTNIn.QTYGTIn, 0),
                                    QtyGTNmatrix = ISNULL(GTNMatrix.QtyGtnMatrix, 0),
                                    QtyInOut = ISNULL(DInOut.QtyDInOut, 0),
                                    QtyStockAdjust = ISNULL(DStkAdjust.QtyStkAdjust, 0),
                                    QtySales = " & IIf(vppAutoDeductStock, "ISNULL(DDetWHLoca.QtySalesWHLoca, 0)", "ISNULL(DSls.QtySales, 0)") & ",
                                    QtyPayable = ISNULL(DPayable.QtyPayable, 0),
                                    QtyPOS = ISNULL(DQtyPos.QtyPOS, 0),
                                    QtyZWWO = ISNULL(DVehLabourPart.QtyZWWOVehLabourPart, 0) + ISNULL(DJobSheet.QtyZWWOJobSheet, 0) ,
                                    isActivate = 1 " & strSqlUpdate

            Else
                strSqlUpdate = strSqlWith & "INSERT INTO m14StockOnhand (Location, StkLoca, StockID, CostValue, DateA, QtyGRN, QtyGTN, QtyGTNmatrix, QtyInOut, QtyStockAdjust, QtySales, QtyPayable, QtyPOS, QtyZWWO)
                                  SELECT
                                    m02SalesDet.CostCode,
                                    m02SalesDet.ItemCode,
                                    m02SalesDet.RefType,
                                    0,
                                    GETDATE(),
                                    ISNULL(GRN.QTYIN, 0),
                                    ISNULL(GTNOut.QTYGTOut, 0) + ISNULL(GTNIn.QTYGTIn, 0),
                                    ISNULL(GTNMatrix.QtyGtnMatrix, 0),
                                    ISNULL(DInOut.QtyDInOut, 0),
                                    ISNULL(DStkAdjust.QtyStkAdjust, 0),
                                    " & IIf(vppAutoDeductStock, "ISNULL(DDetWHLoca.QtySalesWHLoca, 0)", "ISNULL(DSls.QtySales, 0)") & ",
                                    ISNULL(DPayable.QtyPayable, 0),
                                    ISNULL(DQtyPos.QtyPOS, 0),
                                    ISNULL(DVehLabourPart.QtyZWWOVehLabourPart, 0) + ISNULL(DJobSheet.QtyZWWOJobSheet, 0) " & strSqlUpdate
            End If
            cls00Connection.UpdateData(strSqlUpdate)


            m14StockOnHand_RecalAllQty_QuickUpdate = True
        Catch ex As Exception
            m14StockOnHand_RecalAllQty_QuickUpdate = False
            Throw New Exception("<z14Stock.m14StockOnHand_RecalAllQty>")
        End Try
    End Function

    Public Function m14Stock_Onhand(ByVal pStockID As String) As Double
        Try
            Dim vSql As String
            Dim vRsTemp As New DataSet

            vSql = "UPDATE m14Stock Set OnHand = (Select SUM(OnHand) from m14StockOnHand " &
                    "WHERE m14StockOnHand.StockID = m14Stock.StockID) WHERE " &
                    "StockID = '" & cls00Regional.String_Filter(pStockID) & "'"

            cls00Connection.UpdateData(vSql)


            vSql = "UPDATE m14Stock Set OnHand = 0 WHERE OnHand IS NULL AND " &
                    "StockID = '" & cls00Regional.String_Filter(pStockID) & "'"

            cls00Connection.UpdateData(vSql)

            vRsTemp = cls00Connection.getDataSet("SELECT OnHand FROM m14Stock WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "'")
            If RowCount(vRsTemp) <= 0 Then
                m14Stock_Onhand = 0
            Else
                m14Stock_Onhand = Val(GetDsValue(vRsTemp, "OnHand"))
            End If

            vRsTemp.Clear()
            vRsTemp.Dispose()

        Catch ex As Exception
            m14Stock_Onhand = 0
            Throw ex
        End Try
    End Function

    Public Function m14Stock_GstType(ByVal pStockID As String) As String
        m14Stock_GstType = ""
        Try
            Dim dsTemp As DataSet
            dsTemp = New DataSet

            dsTemp = cls00Connection.getDataSet("SELECT GstType FROM m14STOCK WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "'")
            If RowCount(dsTemp) = 0 Then
                m14Stock_GstType = ""
            Else
                m14Stock_GstType = GetDsValue(dsTemp, "GstType")
            End If

            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14Stock_GstType> " & ex.Message)
        End Try
    End Function

    Public Sub m14Stock_OnOrder_Recal(ByVal pStockID As String)
        Dim strSql As String = ""
        Dim dblOnOrder As Double = 0, dblQtyIn As Double = 0
        Dim ds02PO As DataSet = Nothing, dt02PO As DataTable = Nothing

        Try
            ' Retrieve PO for that Stock and check QtyIn from GRN
            strSql = "SELECT A.PoNumber, A.PostStatus, A.CloseStatus, B.RefType, B.QuantityOrder,B.CODE, " _
                  & "B.QuantityIn AS QtyIn, B.QuantityBill FROM m02PO A, m02PoDet B WHERE A.PoNumber = B.PoNumber " _
                  & "AND A.PostStatus = 'P' AND A.CloseStatus <> 'C' " _
                  & "AND ((B.RefType = '" & cls00Regional.String_Filter(pStockID) & "' AND B.SubCode IN ('STCK'" & IIf(vppBkOrderIncludeSTID, ",'STID'", "") & ")) " _
                  & "OR (B.ItemCode = '" & cls00Regional.String_Filter(pStockID) & "' AND B.SubCode = 'JOBN')) "
            ds02PO = cls00Connection.getDataSet(strSql, vpConnStr)

            If RowCount(ds02PO) > 0 Then

                For a = 0 To RowCount(ds02PO) - 1
                    dblQtyIn = pCheckGrnQtyIn(pStockID, GetDsValue(ds02PO, "PONumber", a), Val(GetDsValue(ds02PO, "Code", a)))
                    dblOnOrder = dblOnOrder + Val(GetDsValue(ds02PO, "QuantityOrder", a) - Val(dblQtyIn))
                Next a

            End If

            strSql = "UPDATE m14Stock SET OnOrder = " & dblOnOrder & " WHERE " &
                    "StockID = '" & cls00Regional.String_Filter(pStockID) & "' "
            cls00Connection.UpdateData(strSql)
        Catch ex As Exception
            MsgBox("<z14Stock.m14Stock_OnOrder_Recal> " & ex.Message)
        End Try
    End Sub

    Public Function pCheckGrnQtyIn(ByVal pStockID As String, ByVal pPONumber As String, Optional ByVal pPOCode As Integer = 0) As Double
        Dim strSql As String = "", ds14GRN As DataSet = Nothing, ds14StockIncoming As DataSet = Nothing, dblSumQtyIn As Double = 0
        pCheckGrnQtyIn = 0
        Try

            If pPOCode <> 0 Then
                strSql = "SELECT SUM(B.oQtyIn) AS SumQtyIn FROM m14GRN A, m14GrnDet B WHERE A.GrNote = B.GrNote " _
                      & "AND A.Status = 'P' AND B.Pono = '" & cls00Regional.String_Filter(pPONumber) & "' AND B.POCODE=" & pPOCode & " " _
                      & "AND B.StockID = '" & cls00Regional.String_Filter(pStockID) & "' "
            Else
                strSql = "SELECT SUM(B.oQtyIn) AS SumQtyIn FROM m14GRN A, m14GrnDet B WHERE A.GrNote = B.GrNote " _
                      & "AND A.Status = 'P' AND B.Pono = '" & cls00Regional.String_Filter(pPONumber) & "' " _
                      & "AND B.StockID = '" & cls00Regional.String_Filter(pStockID) & "' "
            End If

            ds14GRN = cls00Connection.getDataSet(strSql)

            If GetDsValue(ds14GRN, "SumQtyIn").Trim <> "" Then
                dblSumQtyIn = Val(GetDsValue(ds14GRN, "SumQtyIn"))
            Else
                If pPOCode <> 0 Then
                    strSql = "SELECT SUM(B.Qty) AS SumQtyIn FROM m14StockIncoming A, m14StockIncomingDet B WHERE A.DocRef = B.DocRef " _
                        & " AND B.PoNumber = '" & cls00Regional.String_Filter(pPONumber) & "' AND B.PoSQLCode=" & pPOCode & " " _
                        & "AND B.StockID = '" & cls00Regional.String_Filter(pStockID) & "' "
                Else
                    strSql = "SELECT SUM(B.Qty) AS SumQtyIn FROM m14StockIncoming A, m14StockIncomingDet B WHERE A.DocRef = B.DocRef " _
                          & " AND B.PoNumber = '" & cls00Regional.String_Filter(pPONumber) & "' " _
                          & "AND B.StockID = '" & cls00Regional.String_Filter(pStockID) & "' "
                End If

                ds14StockIncoming = cls00Connection.getDataSet(strSql)

                If GetDsValue(ds14StockIncoming, "SumQtyIn").Trim <> "" Then
                    dblSumQtyIn = Val(GetDsValue(ds14StockIncoming, "SumQtyIn"))
                End If
            End If

            pCheckGrnQtyIn = dblSumQtyIn
            If pPOCode <> 0 Then
                strSql = "UPDATE m02PoDet SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', QuantityIn = " & dblSumQtyIn _
                                     & "WHERE PoNumber = '" & pPONumber & "' AND (RefType = '" & cls00Regional.String_Filter(pStockID) & "' OR " _
                                     & "ItemCode = '" & cls00Regional.String_Filter(pStockID) & "') AND CODE=" & pPOCode & " AND SubCode='STCK' "
            Else
                strSql = "UPDATE m02PoDet SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', QuantityIn = " & dblSumQtyIn _
                      & "WHERE PoNumber = '" & pPONumber & "' AND (RefType = '" & cls00Regional.String_Filter(pStockID) & "' OR " _
                      & "ItemCode = '" & cls00Regional.String_Filter(pStockID) & "') AND SubCode='STCK' "
            End If
            cls00Connection.UpdateData(strSql)

        Catch ex As Exception
            MsgBox("<z14Stock.pCheckGrnQtyIn> " & ex.Message)
        End Try
    End Function

    Public Sub recalculate_costvalue(ByVal pStockID As String)
        Try
            Dim vSql As String
            vSql = "UPDATE m14Stock Set CostValue = isnull(OnHand,0) * isnull(AvgCost,0) WHERE " &
                    "StockID = '" & cls00Regional.String_Filter(pStockID) & "'"
            cls00Connection.UpdateData(vSql)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Function m14StockOnhand_QtyGRN_Recal(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String,
                                            Optional ByVal pDate As String = "") As Boolean
        Try

            cls00Connection.UpdateData("UPDATE m14StockOnHand SET QtyGRN = 0 WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' " &
                            " AND Location = '" & cls00Regional.String_Filter(pLocation) & "' AND StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' ")

            Dim vSql As String, vSqlCon As String

            vSqlCon = " AND A.StockID = '" & cls00Regional.String_Filter(pStockID) & "' " &
                    "   AND A.Location = '" & cls00Regional.String_Filter(pLocation) & "' " &
                    "   AND A.StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' "
            If IsDate(pDate) Then
                vSqlCon = vSqlCon & " AND B.GrDate > CONVERT(DateTime,'" & pDate & "',103) "
            End If

            vSql = "SELECT SUM(A.QtyIn) as Qty, SUM(A.Value) as Value, A.StockID,A.Location,A.StkLoca " &
                "FROM m14GRNdet A, m14GRN B WHERE A.GrNote=B.GrNote AND B.Status='P' " &
                vSqlCon &
                "GROUP BY A.StockID,A.Location,A.StkLoca "

            Dim vRsTemp As New DataSet
            vRsTemp = cls00Connection.getDataSet(vSql)

            With vRsTemp
                For I = 0 To RowCount(vRsTemp) - 1
                    Call m14StockLocation_SET_QtyGRN(Trim$(GetDsValue(vRsTemp, "stockid", I)), Trim$(GetDsValue(vRsTemp, "Location", I)), Trim$(GetDsValue(vRsTemp, "stkloca", I)), Val(GetDsValue(vRsTemp, "Qty", I)))
                Next I
            End With

            vRsTemp.Clear()
            vRsTemp.Dispose()
            m14StockOnhand_QtyGRN_Recal = True
        Catch ex As Exception
            m14StockOnhand_QtyGRN_Recal = False
            Throw ex
        End Try
    End Function

    Public Sub m14StockLocation_SET_QtyGRN(ByVal pStockID As String,
                                    ByVal pLocation As String,
                                    ByVal pStkLoca As String,
                                    ByVal pQty As Double)
        Try
            Dim vSql As String = "", vSql1 As String = ""
            Dim vRsTemp As New DataSet

            'Modify the onhand qty
            vSql = "Select * from m14StockOnHand Where " &
                    "StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                    "Location = '" & cls00Regional.String_Filter(pLocation) & "' AND " &
                    "StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "'"
            vRsTemp = cls00Connection.getDataSet(vSql)

            If RowCount(vRsTemp) <= 0 Then
                vSql = " INSERT INTO m14StockOnhand (Location,StkLoca,StockID,QtyGRN,CostValue,DateA) " &
                       " Values ('" & cls00Regional.String_Filter(pLocation) & "', '" & cls00Regional.String_Filter(pStkLoca) & "','" & cls00Regional.String_Filter(pStockID) & "', " &
                         pQty & "," & 0 & "," & "CONVERT(DATETIME,'" & Now & "', 103) )"

            Else
                vSql = " UPDATE m14StockOnHand Set QtyGRN = " & pQty & " , isActivate = 1 WHERE " &
                       " StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                       " StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' AND " &
                       " Location = '" & cls00Regional.String_Filter(pLocation) & "'"
            End If

            If vSql1 <> "" Then cls00Connection.UpdateData(vSql1)
            cls00Connection.UpdateData(vSql)

            vRsTemp.Clear()
            vRsTemp.Dispose()

            Exit Sub
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Function m14StockOnhand_QtyGTN_Recal(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String,
                                            Optional ByVal pDate As String = "") As Boolean
        Try

            cls00Connection.UpdateData("UPDATE m14StockOnHand SET QtyGTN = 0 WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' " &
                            " AND Location = '" & cls00Regional.String_Filter(pLocation) & "' AND StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' ")

            Dim vSql As String = "", vSqlCon As String = ""

            vSqlCon = " AND A.StockID  = '" & cls00Regional.String_Filter(pStockID) & "' " &
                            "   AND A.Location = '" & cls00Regional.String_Filter(pLocation) & "' " &
                            "   AND A.StkLoca  = '" & cls00Regional.String_Filter(pStkLoca) & "' "

            If IsDate(pDate) Then
                vSqlCon = vSqlCon & " AND B.GtDate > CONVERT(DateTime,'" & pDate & "',103) "
            End If

            Dim vRsTemp As New DataSet

            vSql = "SELECT SUM(A.Qty) as Qty, A.StockID,A.Location,A.StkLoca " &
                "FROM m14GTNdet A, m14GTN B WHERE A.GTNote=B.GTNote AND B.Status='P' " &
                 vSqlCon &
                "GROUP BY A.StockID,A.Location,A.StkLoca "
            vRsTemp = cls00Connection.getDataSet(vSql)

            With vRsTemp
                For i = 0 To RowCount(vRsTemp) - 1
                    'Transfer From

                    Call m14StockLocation_ADD_QtyGTN(Trim$(GetDsValue(vRsTemp, "stockid", i)), Trim$(GetDsValue(vRsTemp, "Location", i)), Trim$(GetDsValue(vRsTemp, "stkloca", i)), -Val(GetDsValue(vRsTemp, "Qty", i)))
                Next i
            End With

            vSqlCon = " AND A.StockID   = '" & cls00Regional.String_Filter(pStockID) & "' " &
                    "   AND A.Location2 = '" & cls00Regional.String_Filter(pLocation) & "' " &
                    "   AND A.StkLoca2  = '" & cls00Regional.String_Filter(pStkLoca) & "' "
            If IsDate(pDate) Then
                vSqlCon = vSqlCon & " AND B.GtDate > CONVERT(DateTime,'" & pDate & "',103) "
            End If

            vSql = "SELECT SUM(A.Qty) as Qty, A.StockID,A.Location2,A.StkLoca2 " &
                "FROM m14GTNdet A, m14GTN B WHERE A.GTNote=B.GTNote AND B.Status='P' " &
                 vSqlCon &
                "GROUP BY A.StockID,A.Location2,A.StkLoca2 "
            vRsTemp = cls00Connection.getDataSet(vSql)

            With vRsTemp
                For i = 0 To RowCount(vRsTemp) - 1
                    'Transfer To
                    Call m14StockLocation_ADD_QtyGTN(Trim$(GetDsValue(vRsTemp, "stockid", i)), Trim$(GetDsValue(vRsTemp, "Location2", i)), Trim$(GetDsValue(vRsTemp, "stkloca2", i)), Val(GetDsValue(vRsTemp, "Qty", i)))
                Next i
            End With

            vRsTemp.Clear()
            vRsTemp.Dispose()
            m14StockOnhand_QtyGTN_Recal = True
        Catch ex As Exception
            m14StockOnhand_QtyGTN_Recal = False
            Throw ex
        End Try
    End Function

    Public Sub m14StockLocation_ADD_QtyGTN(ByVal pStockID As String,
                                    ByVal pLocation As String,
                                    ByVal pStkLoca As String,
                                    ByVal pQty As Double)
        Try
            Dim vSql As String = "", vSql1 As String = ""
            Dim vRsTemp As New DataSet

            'Modify the onhand qty
            vSql = "Select * from m14StockOnHand Where " &
                    "StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                    "Location = '" & cls00Regional.String_Filter(pLocation) & "' AND " &
                    "StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "'"
            vRsTemp = cls00Connection.getDataSet(vSql)

            If RowCount(vRsTemp) <= 0 Then
                vSql = "INSERT INTO m14StockOnhand (Location,StkLoca,StockID,QtyGTN,CostValue,DateA) " &
                "Values ('" & cls00Regional.String_Filter(pLocation) & "', '" & cls00Regional.String_Filter(pStkLoca) & "','" &
                cls00Regional.String_Filter(pStockID) & "', " & pQty & "," & 0 & "," &
                "CONVERT(DATETIME,'" & Now & "', 103) )"

            Else
                vSql = "UPDATE m14StockOnHand Set QtyGTN = QtyGTN + " & pQty & " , isActivate = 1 WHERE " &
                "StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                "StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' AND " &
                "Location = '" & cls00Regional.String_Filter(pLocation) & "'"
            End If

            If vSql1 <> "" Then cls00Connection.UpdateData(vSql1)
            cls00Connection.UpdateData(vSql)

            vRsTemp.Clear()
            vRsTemp.Dispose()

        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Function m14StockOnhand_QtyGTNmatrix_Recal(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String,
                                                  Optional ByVal pDate As String = "") As Boolean
        Try

            cls00Connection.UpdateData("UPDATE m14StockOnHand SET QtyGTNmatrix = 0 WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' " &
                            " AND Location = '" & cls00Regional.String_Filter(pLocation) & "' AND StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' ")

            cls00Connection.UpdateData("UPDATE m14StockTrans SET QtyIn = 0 WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND QtyIn IS NULL AND  TrType = 'GTMA'  " &
                            " AND Location = '" & cls00Regional.String_Filter(pLocation) & "' AND StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' ")

            cls00Connection.UpdateData("UPDATE m14StockTrans SET QtyOut = 0 WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND QtyOut IS NULL AND  TrType = 'GTMA'  " &
                            " AND Location = '" & cls00Regional.String_Filter(pLocation) & "' AND StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' ")

            Dim vSql As String, vSqlCon As String
            vSqlCon = " AND A.StockID = '" & cls00Regional.String_Filter(pStockID) & "' " &
                    "   AND A.Location= '" & cls00Regional.String_Filter(pLocation) & "' " &
                    "   AND A.StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' "

            If IsDate(pDate) Then
                vSqlCon = vSqlCon & " AND A.TrDate > CONVERT(DateTime,'" & pDate & "',103) "
            End If

            vSql = "SELECT SUM(A.QtyIn)-SUM(A.QtyOut) as Qty,A.StockID,A.Location,A.StkLoca " &
                "FROM m14StockTrans A WHERE 1=1 " &
                vSqlCon &
                "AND A.TrType = 'GTMA' " &
                "GROUP BY A.StockID,A.Location,A.StkLoca "

            Dim vRsTemp As New DataSet
            vRsTemp = cls00Connection.getDataSet(vSql)

            With vRsTemp
                For i = 0 To RowCount(vRsTemp) - 1
                    Call m14StockLocation_SET_QtyGTNmatrix(Trim$(GetDsValue(vRsTemp, "stockid", i)), Trim$(GetDsValue(vRsTemp, "Location", i)), Trim$(GetDsValue(vRsTemp, "stkloca", i)), Val(GetDsValue(vRsTemp, "Qty", i)))
                Next i
            End With

            vRsTemp.Clear()
            vRsTemp.Dispose()
            m14StockOnhand_QtyGTNmatrix_Recal = True
        Catch ex As Exception
            m14StockOnhand_QtyGTNmatrix_Recal = False
            Throw ex
        End Try
    End Function

    Public Sub m14StockLocation_SET_QtyGTNmatrix(ByVal pStockID As String,
                                    ByVal pLocation As String,
                                    ByVal pStkLoca As String,
                                    ByVal pQty As Double)
        Try
            Dim vSql As String = "", vSql1 As String = ""
            Dim vRsTemp As New DataSet

            'Modify the onhand qty
            vSql = "SELECT * from m14StockOnHand Where " &
                    "StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                    "Location = '" & cls00Regional.String_Filter(pLocation) & "' AND " &
                    "StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "'"
            vRsTemp = cls00Connection.getDataSet(vSql)

            If RowCount(vRsTemp) <= 0 Then
                vSql = "INSERT INTO m14StockOnhand (Location,StkLoca,StockID,QtyGTNmatrix,CostValue,DateA) " &
                "Values ('" & cls00Regional.String_Filter(pLocation) & "', '" & cls00Regional.String_Filter(pStkLoca) & "','" &
                cls00Regional.String_Filter(pStockID) & "', " & pQty & "," & 0 & "," &
                "CONVERT(DATETIME,'" & Now & "', 103) )"

            Else
                vSql = "UPDATE m14StockOnHand Set QtyGTNmatrix = " & pQty & " , isActivate = 1 WHERE " &
                "StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                "StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' AND " &
                "Location = '" & cls00Regional.String_Filter(pLocation) & "'"
            End If

            If vSql1 <> "" Then cls00Connection.UpdateData(vSql1)
            cls00Connection.UpdateData(vSql)


            vRsTemp.Clear()
            vRsTemp.Dispose()

        Catch ex As Exception
            Throw New Exception("<z14Stock.m14StockLocation_SET_QtyGTNmatrix> " & pStockID & " - " & pLocation & " - " & pStkLoca & ex.Message)
        End Try
    End Sub

    Public Function m14StockOnhand_QtyInOut_Recal(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String,
                                              Optional ByVal pDate As String = "") As Boolean
        Try

            cls00Connection.UpdateData("UPDATE m14StockOnHand SET QtyInOut = 0 WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' " &
                            " AND Location = '" & cls00Regional.String_Filter(pLocation) & "' AND StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' ")

            cls00Connection.UpdateData("UPDATE m14StockTrans SET QtyIn = 0 WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND QtyIn IS NULL " &
                            " AND Location = '" & cls00Regional.String_Filter(pLocation) & "' AND StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' ")

            cls00Connection.UpdateData("UPDATE m14StockTrans SET QtyOut = 0 WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND QtyOut IS NULL " &
                            " AND Location = '" & cls00Regional.String_Filter(pLocation) & "' AND StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' ")

            Dim vSql As String, vSqlCon As String
            vSqlCon = " AND A.StockID = '" & cls00Regional.String_Filter(pStockID) & "' " &
                    "   AND A.Location= '" & cls00Regional.String_Filter(pLocation) & "' " &
                    "   AND A.StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' "
            If IsDate(pDate) Then
                vSqlCon = vSqlCon & " AND A.TrDate > CONVERT(DateTime,'" & pDate & "',103) "
            End If

            vSql = "SELECT SUM(A.QtyIn)-SUM(A.QtyOut) as Qty, A.StockID,A.Location,A.StkLoca " &
                "FROM m14StockTrans A WHERE 1=1 " &
                 vSqlCon &
                "AND (A.TrType='CLDS' OR A.TrType='DIIN' OR A.TrType='DIOT' OR A.TrType='TRIN' OR A.TrType='TROT' OR A.TrType='ASBL' OR A.TrType='DIAS' OR (A.TrType='ARIN' AND A.SubTrType='KIT') OR (A.TrType='ZPOS' AND A.SubTrType='KIT')) " &
                "GROUP BY A.StockID,A.Location,A.StkLoca "

            Dim vRsTemp As New DataSet
            vRsTemp = cls00Connection.getDataSet(vSql)

            With vRsTemp
                For i = 0 To RowCount(vRsTemp) - 1
                    Call m14StockLocation_SET_QtyInOut(Trim$(GetDsValue(vRsTemp, "stockid", i)), Trim$(GetDsValue(vRsTemp, "Location", i)), Trim$(GetDsValue(vRsTemp, "stkloca", i)), Val(GetDsValue(vRsTemp, "Qty", i)))
                Next i
            End With

            vRsTemp.Clear()
            vRsTemp.Dispose()
            m14StockOnhand_QtyInOut_Recal = True
        Catch ex As Exception
            m14StockOnhand_QtyInOut_Recal = False
            Throw New Exception("<z14Stock.m14StockOnhand_QtyInOut_Recal> " & pStockID & " - " & pLocation & " - " & pStkLoca & ex.Message)
        End Try
    End Function

    Public Sub m14StockLocation_SET_QtyInOut(ByVal pStockID As String,
                                    ByVal pLocation As String,
                                    ByVal pStkLoca As String,
                                    ByVal pQty As Double)
        Try
            Dim vSql As String = "", vSql1 As String = ""
            Dim vRsTemp As New DataSet

            'Modify the onhand qty
            vSql = "Select * from m14StockOnHand Where " &
                    "StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                    "Location = '" & cls00Regional.String_Filter(pLocation) & "' AND " &
                    "StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "'"
            vRsTemp = cls00Connection.getDataSet(vSql)

            If RowCount(vRsTemp) <= 0 Then
                vSql = "INSERT INTO m14StockOnhand (Location,StkLoca,StockID,QtyInOut,CostValue,DateA) " &
                "Values ('" & cls00Regional.String_Filter(pLocation) & "', '" & cls00Regional.String_Filter(pStkLoca) & "','" &
                cls00Regional.String_Filter(pStockID) & "', " & pQty & "," & 0 & "," &
                "CONVERT(DATETIME,'" & Now & "', 103) )"

            Else
                vSql = "UPDATE m14StockOnHand Set QtyInOut = " & pQty & " , isActivate = 1 WHERE " &
                "StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                "StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' AND " &
                "Location = '" & cls00Regional.String_Filter(pLocation) & "'"
            End If

            If vSql1 <> "" Then cls00Connection.UpdateData(vSql1)
            cls00Connection.UpdateData(vSql)

            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            Throw New Exception("<z14Stock.m14StockLocation_SET_QtyInOut> " & pStockID & " - " & pLocation & " - " & pStkLoca & ex.Message)
        End Try
    End Sub

    Public Function m14StockOnhand_QtyStockAdjust_Recal(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String,
                                                    Optional ByVal pDate As String = "") As Boolean
        Try

            cls00Connection.UpdateData("UPDATE m14StockOnHand SET QtyStockAdjust = 0 WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' " &
                            " AND Location = '" & cls00Regional.String_Filter(pLocation) & "' AND StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' ")

            Dim vSql As String, vSqlCon As String
            vSqlCon = " AND A.StockID = '" & cls00Regional.String_Filter(pStockID) & "' " &
                    "   AND A.Location= '" & cls00Regional.String_Filter(pLocation) & "' " &
                    "   AND A.StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' "
            If IsDate(pDate) Then
                vSqlCon = vSqlCon & " AND B.AdjustDate > CONVERT(DateTime,'" & pDate & "',103) "
            End If

            vSql = "SELECT SUM(A.VarQty) as Qty, SUM(A.Variance) as Value, A.StockID,A.Location,A.StkLoca " &
                "FROM m14StockAdjustdet A, m14StockAdjust B WHERE A.AdjustNo=B.AdjustNo AND B.Status='P' " &
                 vSqlCon &
                "GROUP BY A.StockID,A.Location,A.StkLoca "

            Dim vRsTemp As New DataSet
            vRsTemp = cls00Connection.getDataSet(vSql)

            With vRsTemp
                For i = 0 To RowCount(vRsTemp) - 1
                    Call m14StockLocation_SET_QtyStockAdjust(Trim$(GetDsValue(vRsTemp, "stockid", i)), Trim$(GetDsValue(vRsTemp, "Location", i)), Trim$(GetDsValue(vRsTemp, "stkloca", i)), Val(GetDsValue(vRsTemp, "Qty", i)))
                Next i
            End With

            vRsTemp.Clear()
            vRsTemp.Dispose()
            m14StockOnhand_QtyStockAdjust_Recal = True
        Catch ex As Exception
            m14StockOnhand_QtyStockAdjust_Recal = False
            Throw New Exception("<z14Stock.m14StockOnhand_QtyStockAdjust_Recal> " & pStockID & " - " & pLocation & " - " & pStkLoca & ex.Message)
        End Try
    End Function

    Public Sub m14StockLocation_SET_QtyStockAdjust(ByVal pStockID As String,
                                    ByVal pLocation As String,
                                    ByVal pStkLoca As String,
                                    ByVal pQty As Double)
        Try
            Dim vSql As String = "", vSql1 As String = ""
            Dim vRsTemp As New DataSet

            'Modify the onhand qty
            vSql = "Select * from m14StockOnHand Where " &
                    "StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                    "Location = '" & cls00Regional.String_Filter(pLocation) & "' AND " &
                    "StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "'"
            vRsTemp = cls00Connection.getDataSet(vSql)

            If RowCount(vRsTemp) <= 0 Then
                vSql = "INSERT INTO m14StockOnhand (Location,StkLoca,StockID,QtyStockAdjust,CostValue,DateA) " &
                "Values ('" & cls00Regional.String_Filter(pLocation) & "', '" & cls00Regional.String_Filter(pStkLoca) & "','" &
                cls00Regional.String_Filter(pStockID) & "', " & pQty & "," & 0 & "," &
                "CONVERT(DATETIME,'" & Now & "', 103) )"

            Else
                vSql = "UPDATE m14StockOnHand Set QtyStockAdjust = " & pQty & " , isActivate = 1 WHERE " &
                "StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                "StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' AND " &
                "Location = '" & cls00Regional.String_Filter(pLocation) & "'"
            End If

            If vSql1 <> "" Then cls00Connection.UpdateData(vSql1)
            cls00Connection.UpdateData(vSql)

            vRsTemp.Clear()
            vRsTemp.Dispose()

        Catch ex As Exception
            Throw New Exception("<z14Stock.m14StockLocation_SET_QtyStockAdjust> " & pStockID & " - " & pLocation & " - " & pStkLoca & ex.Message)
        End Try
    End Sub

    Public Function m14StockOnhand_QtySales_Recal(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String,
                                              Optional ByVal pDate As String = "") As Boolean
        Try

            cls00Connection.UpdateData("UPDATE m14StockOnHand SET QtySales = 0 WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' " &
                            " AND Location = '" & cls00Regional.String_Filter(pLocation) & "' AND StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' ")

            Dim vSql As String, vSqlCon As String
            vSqlCon = " AND A.RefType = '" & cls00Regional.String_Filter(pStockID) & "'  AND (A.SubCode = 'STCK' " & IIf(vppDeductStockBy.ToUpper = "SALESINVOICE", "OR A.SubCode = 'EATS'", "") & ") " &
                    "   AND A.CostCode= '" & cls00Regional.String_Filter(pLocation) & "' AND A.ItemCode= '" & cls00Regional.String_Filter(pStkLoca) & "' "
            If IsDate(pDate) Then
                vSqlCon = vSqlCon & " AND B.SalesDate > CONVERT(DateTime,'" & pDate & "',103) "
            End If

            vSql = "SELECT SUM(A.Quantity) as Qty, SUM(A.AppliedBase) as Value, A.RefType,A.CostCode,A.ItemCode " &
              "FROM m02SalesDet A, m02Sales B WHERE A.VoucherNumber=B.VoucherNumber AND B.PostStatus='P'  " &
               vSqlCon &
              "GROUP BY A.RefType,A.CostCode,A.ItemCode "

            Dim vRsTemp As New DataSet
            vRsTemp = cls00Connection.getDataSet(vSql)

            With vRsTemp
                For i = 0 To RowCount(vRsTemp) - 1
                    Call m14StockLocation_SET_QtySales(Trim$(GetDsValue(vRsTemp, "RefType", i)), Trim$(GetDsValue(vRsTemp, "CostCode", i)), Trim$(GetDsValue(vRsTemp, "ItemCode", i)), Val(GetDsValue(vRsTemp, "Qty", i)))
                Next i
            End With
            vRsTemp.Clear()
            vRsTemp.Dispose()
            m14StockOnhand_QtySales_Recal = True
        Catch ex As Exception
            m14StockOnhand_QtySales_Recal = False
            Throw New Exception("<z14Stock.m14StockOnhand_QtySales_Recal> " & pStockID & " - " & pLocation & " - " & pStkLoca & ex.Message)
        End Try
    End Function
    Public Function m14StockOnhand_QtySales_Recal_WHLOCA(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String,
                                             Optional ByVal pDate As String = "") As Boolean
        Try

            cls00Connection.UpdateData("UPDATE m14StockOnHand SET QtySales = 0 WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' " &
                            " AND Location = '" & cls00Regional.String_Filter(pLocation) & "' AND StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' ")

            Dim vSql As String, vSqlCon As String
            vSqlCon = " AND A.StockID = '" & cls00Regional.String_Filter(pStockID) & "'   " &
                    "   AND A.Location= '" & cls00Regional.String_Filter(pLocation) & "' AND A.StkLoca= '" & cls00Regional.String_Filter(pStkLoca) & "' "

            If IsDate(pDate) Then
                vSqlCon = vSqlCon & " AND C.SalesDate > CONVERT(DateTime,'" & pDate & "',103) "
            End If

            vSql = "SELECT SUM(A.QtyWHLoca) as Qty,  A.StockID,A.Location,A.StkLoca " &
              "FROM m02SalesDetWhLoca A inner join m02salesDet B on A.RefSQLID=B.Code inner join m02Sales C on B.VoucherNumber=C.VoucherNumber  where C.PostStatus='P'  " &
               vSqlCon &
              "GROUP BY A.StockID,A.Location,A.StkLoca "

            Dim vRsTemp As New DataSet
            vRsTemp = cls00Connection.getDataSet(vSql)

            With vRsTemp
                For i = 0 To RowCount(vRsTemp) - 1
                    Call m14StockLocation_SET_QtySales_WHLoca(Trim$(GetDsValue(vRsTemp, "StockID", i)), Trim$(GetDsValue(vRsTemp, "Location", i)), Trim$(GetDsValue(vRsTemp, "StkLoca", i)), Val(GetDsValue(vRsTemp, "Qty", i)))
                Next i
            End With
            vRsTemp.Clear()
            vRsTemp.Dispose()
            m14StockOnhand_QtySales_Recal_WHLOCA = True
        Catch ex As Exception
            m14StockOnhand_QtySales_Recal_WHLOCA = False
            Throw New Exception("<z14Stock.m14StockOnhand_QtySales_Recal> " & pStockID & " - " & pLocation & " - " & pStkLoca & ex.Message)
        End Try
    End Function
    Public Sub m14StockLocation_SET_QtySales_WHLoca(ByVal pStockID As String,
                                  ByVal pLocation As String,
                                  ByVal pStkLoca As String,
                                  ByVal pQty As Double)
        Try
            Dim vSql As String = "", vSql1 As String = ""
            Dim vRsTemp As New DataSet

            'Modify the onhand qty
            vSql = "Select * from m14StockOnHand Where " &
                    "StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                    "Location = '" & cls00Regional.String_Filter(pLocation) & "' AND " &
                    "StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "'"
            vRsTemp = cls00Connection.getDataSet(vSql)

            If RowCount(vRsTemp) <= 0 Then
                vSql = "INSERT INTO m14StockOnhand (Location,StkLoca,StockID,QtySales,CostValue,DateA) " &
                "Values ('" & cls00Regional.String_Filter(pLocation) & "', '" & cls00Regional.String_Filter(pStkLoca) & "','" &
                cls00Regional.String_Filter(pStockID) & "', " & pQty & "," & 0 & "," &
                "CONVERT(DATETIME,'" & Now & "', 103) )"

            Else
                vSql = "UPDATE m14StockOnHand Set QtySales = " & pQty & " , isActivate = 1 WHERE " &
                "StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                "StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' AND " &
                "Location = '" & cls00Regional.String_Filter(pLocation) & "'"
            End If

            If vSql1 <> "" Then cls00Connection.UpdateData(vSql1)
            cls00Connection.UpdateData(vSql)

            vRsTemp.Clear()
            vRsTemp.Dispose()

        Catch ex As Exception
            Throw New Exception("<z14Stock.m14StockLocation_SET_QtySales> " & pStockID & " - " & pLocation & " - " & pStkLoca & ex.Message)
        End Try
    End Sub
    Public Sub m14StockLocation_SET_QtySales(ByVal pStockID As String,
                                    ByVal pLocation As String,
                                    ByVal pStkLoca As String,
                                    ByVal pQty As Double)
        Try
            Dim vSql As String = "", vSql1 As String = ""
            Dim vRsTemp As New DataSet

            'Modify the onhand qty
            vSql = "Select * from m14StockOnHand Where " &
                    "StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                    "Location = '" & cls00Regional.String_Filter(pLocation) & "' AND " &
                    "StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "'"
            vRsTemp = cls00Connection.getDataSet(vSql)

            If RowCount(vRsTemp) <= 0 Then
                vSql = "INSERT INTO m14StockOnhand (Location,StkLoca,StockID,QtySales,CostValue,DateA) " &
                "Values ('" & cls00Regional.String_Filter(pLocation) & "', '" & cls00Regional.String_Filter(pStkLoca) & "','" &
                cls00Regional.String_Filter(pStockID) & "', " & pQty & "," & 0 & "," &
                "CONVERT(DATETIME,'" & Now & "', 103) )"

            Else
                vSql = "UPDATE m14StockOnHand Set QtySales = " & pQty & " , isActivate = 1 WHERE " &
                "StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                "StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' AND " &
                "Location = '" & cls00Regional.String_Filter(pLocation) & "'"
            End If

            If vSql1 <> "" Then cls00Connection.UpdateData(vSql1)
            cls00Connection.UpdateData(vSql)

            vRsTemp.Clear()
            vRsTemp.Dispose()

        Catch ex As Exception
            Throw New Exception("<z14Stock.m14StockLocation_SET_QtySales> " & pStockID & " - " & pLocation & " - " & pStkLoca & ex.Message)
        End Try
    End Sub

    Public Function m14StockOnhand_QtyPayable_Recal(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String,
                                                Optional ByVal pDate As String = "") As Boolean
        Try
            cls00Connection.UpdateData("UPDATE m14StockOnHand SET QtyPayable = 0 WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' " &
                            " AND Location = '" & cls00Regional.String_Filter(pLocation) & "' AND StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' ")

            Dim vSql As String, vSqlCon As String
            vSqlCon = " AND A.RefType = '" & cls00Regional.String_Filter(pStockID) & "'  AND A.SubCode = 'STCK' " &
                    "   AND A.CostCode= '" & cls00Regional.String_Filter(pLocation) & "' AND A.ItemCode= '" & cls00Regional.String_Filter(pStkLoca) & "' "
            If IsDate(pDate) Then
                vSqlCon = vSqlCon & " AND B.SalesDate > CONVERT(DateTime,'" & pDate & "',103) "
            End If

            vSql = "SELECT SUM(A.Quantity) as Qty, SUM(A.AppliedBase) as Value, A.RefType,A.CostCode,A.ItemCode " &
                "FROM m02PayableDet A, m02Payable B WHERE A.VoucherNumber=B.VoucherNumber AND B.PostStatus='P' AND (B.Project IS NULL OR B.Project='') " &
                 vSqlCon &
                "GROUP BY A.RefType,A.CostCode,A.ItemCode "

            Dim vRsTemp As New DataSet
            vRsTemp = cls00Connection.getDataSet(vSql)

            With vRsTemp
                For i = 0 To RowCount(vRsTemp) - 1
                    Call m14StockLocation_SET_QtyPayable(Trim$(GetDsValue(vRsTemp, "RefType", i)), Trim$(GetDsValue(vRsTemp, "CostCode", i)), Trim$(GetDsValue(vRsTemp, "ItemCode", i)), Val(GetDsValue(vRsTemp, "Qty", i)))
                Next i
            End With

            vRsTemp.Clear()
            vRsTemp.Dispose()

            m14StockOnhand_QtyPayable_Recal = True
        Catch ex As Exception
            m14StockOnhand_QtyPayable_Recal = False
            Throw New Exception("<z14Stock.m14StockOnhand_QtyPayable_Recal> " & pStockID & " - " & pLocation & " - " & pStkLoca & ex.Message)
        End Try
    End Function

    Public Sub m14StockLocation_SET_QtyPayable(ByVal pStockID As String,
                                    ByVal pLocation As String,
                                    ByVal pStkLoca As String,
                                    ByVal pQty As Double)
        Try
            Dim vSql As String = "", vSql1 As String = ""
            Dim vRsTemp As New DataSet

            'Modify the onhand qty
            vSql = "Select * from m14StockOnHand Where " &
                    "StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                    "Location = '" & cls00Regional.String_Filter(pLocation) & "' AND " &
                    "StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "'"
            vRsTemp = cls00Connection.getDataSet(vSql)

            If RowCount(vRsTemp) <= 0 Then
                vSql = "INSERT INTO m14StockOnhand (Location,StkLoca,StockID,QtyPayable,CostValue,DateA) " &
                "Values ('" & cls00Regional.String_Filter(pLocation) & "', '" & cls00Regional.String_Filter(pStkLoca) & "','" &
                cls00Regional.String_Filter(pStockID) & "', " & pQty & "," & 0 & "," &
                "CONVERT(DATETIME,'" & Now & "', 103) )"

            Else
                vSql = "UPDATE m14StockOnHand Set QtyPayable = " & pQty & "  , isActivate = 1 WHERE " &
                "StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                "StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' AND " &
                "Location = '" & cls00Regional.String_Filter(pLocation) & "'"
            End If

            If vSql1 <> "" Then cls00Connection.UpdateData(vSql1)
            cls00Connection.UpdateData(vSql)

            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            Throw New Exception("<z14Stock.m14StockOnhand_QtyPayable_Recal> " & pStockID & " - " & pLocation & " - " & pStkLoca & ex.Message)
        End Try
    End Sub

    Public Function m14StockOnhand_QtyPOS_Recal(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String,
                                                Optional ByVal pDate As String = "") As Boolean
        Try

            cls00Connection.UpdateData("UPDATE m14StockOnHand SET QtyPOS = 0 WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' " &
                            " AND Location = '" & cls00Regional.String_Filter(pLocation) & "' AND StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' ")

            Dim vSql As String, vSqlCon As String

            vSqlCon = " AND A.RefType = '" & cls00Regional.String_Filter(pStockID) & "'  AND A.SubCode = 'STCK' " &
                    "   AND A.Location= '" & cls00Regional.String_Filter(pLocation) & "' AND A.Location = '" & cls00Regional.String_Filter(pStkLoca) & "' "

            If IsDate(pDate) Then
                vSqlCon = " AND B.SalesDate > CONVERT(DateTime,'" & pDate & "',103) "
            End If

            vSql = "SELECT SUM(A.Quantity) as Qty, SUM(A.GmCost * A.Quantity) as Value, A.RefType,B.Location " &
                "FROM m02POSSalesDet A, m02POSSales B WHERE A.SalesNo=B.SalesNo AND B.Status='P' AND B.Type='SL' " &
                 vSqlCon &
                "GROUP BY A.RefType,B.Location "

            Dim vRsTemp As New DataSet
            vRsTemp = cls00Connection.getDataSet(vSql)

            With vRsTemp
                For i = 0 To RowCount(vRsTemp) - 1
                    Call m14StockLocation_SET_QtyPOS(Trim$(GetDsValue(vRsTemp, "RefType", i)), Trim$(GetDsValue(vRsTemp, "Location", i)), Trim$(GetDsValue(vRsTemp, "Location", i)), Val(GetDsValue(vRsTemp, "Qty", i)))
                Next i
            End With

            vRsTemp.Clear()
            vRsTemp.Dispose()

            m14StockOnhand_QtyPOS_Recal = True
        Catch ex As Exception
            m14StockOnhand_QtyPOS_Recal = False
            Throw New Exception("<z14Stock.m14StockOnhand_QtyPOS_Recal> " & pStockID & " - " & pLocation & " - " & pStkLoca & ex.Message)
        End Try
    End Function

    Public Sub m14StockLocation_SET_QtyPOS(ByVal pStockID As String,
                                    ByVal pLocation As String,
                                    ByVal pStkLoca As String,
                                    ByVal pQty As Double)
        Try
            Dim vSql As String = "", vSql1 As String = ""
            Dim vRsTemp As New DataSet

            'Modify the onhand qty
            vSql = "Select * from m14StockOnHand Where " &
                    "StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                    "Location = '" & cls00Regional.String_Filter(pLocation) & "' AND " &
                    "StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "'"
            vRsTemp = cls00Connection.getDataSet(vSql)

            If RowCount(vRsTemp) <= 0 Then
                vSql = "INSERT INTO m14StockOnhand (Location,StkLoca,StockID,QtyPOS,CostValue,DateA) " &
                "Values ('" & cls00Regional.String_Filter(pLocation) & "', '" & cls00Regional.String_Filter(pStkLoca) & "','" &
                cls00Regional.String_Filter(pStockID) & "', " & pQty & "," & 0 & "," &
                "CONVERT(DATETIME,'" & Now & "', 103) )"

            Else
                vSql = "UPDATE m14StockOnHand Set QtyPOS = " & pQty & " , isActivate = 1 WHERE " &
                "StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                "StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' AND " &
                "Location = '" & cls00Regional.String_Filter(pLocation) & "'"
            End If

            If vSql1 <> "" Then cls00Connection.UpdateData(vSql1)
            cls00Connection.UpdateData(vSql)

            vRsTemp.Clear()
            vRsTemp.Dispose()

        Catch ex As Exception
            Throw New Exception("<z14Stock.m14StockLocation_SET_QtyPOS> " & pStockID & " - " & pLocation & " - " & pStkLoca & ex.Message)
        End Try
    End Sub

    Public Function m14StockOnhand_QtyZWWO_Recal(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String,
                                            Optional ByVal pDate As String = "") As Boolean
        Try

            cls00Connection.UpdateData("UPDATE m14StockOnHand SET QtyZWWO = 0 WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' " &
                            " AND Location = '" & cls00Regional.String_Filter(pLocation) & "' AND StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' ")

            Dim vSql As String, vSqlCon As String

            vSqlCon = " AND Reference = '" & cls00Regional.String_Filter(pStockID) & "'  AND Type = 'STCK' " &
                    "   AND Location= '" & cls00Regional.String_Filter(pLocation) & "' AND StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' "

            If IsDate(pDate) Then
                vSqlCon = vSqlCon & " AND ((ActionDate > CONVERT(DateTime,'" & pDate & "',103) and UpdateReverseDate is null ) or (UpdateReverseDate > CONVERT(DateTime,'" & pDate & "',103) and UpdateReverseDate is not null)) "
            End If

            vSql = "SELECT SUM(Quantity) as Qty, Reference, Location, StkLoca " &
                "FROM m19VehLabourPart  where 1=1 and Status = 'P' " &
                 vSqlCon &
                "GROUP BY Reference,Location,StkLoca "

            Dim vRsTemp As New DataSet
            vRsTemp = cls00Connection.getDataSet(vSql)

            With vRsTemp
                For i = 0 To RowCount(vRsTemp) - 1
                    Call m14StockLocation_SET_QtyZWWO(Trim$(GetDsValue(vRsTemp, "Reference", i)), Trim$(GetDsValue(vRsTemp, "Location", i)), Trim$(GetDsValue(vRsTemp, "StkLoca", i)), Val(GetDsValue(vRsTemp, "Qty", i)), False)
                Next i
            End With

            vRsTemp.Clear()
            vRsTemp.Dispose()

            m14StockOnhand_QtyZWWO_Recal = True
        Catch ex As Exception
            m14StockOnhand_QtyZWWO_Recal = False
            Throw New Exception("<z14Stock.m14StockOnhand_QtyZWWO_Recal> " & pStockID & " - " & pLocation & " - " & pStkLoca & ex.Message)
        End Try
    End Function

    Public Function m14StockOnhand_QtyZWWO_JOBS_Recal(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String) As Boolean
        Try
            Dim vSql As String, vSqlCon As String

            vSqlCon = " AND Reference = '" & cls00Regional.String_Filter(pStockID) & "'  AND SubCode = 'STCK' " &
                    "   AND Location= '" & cls00Regional.String_Filter(pLocation) & "' AND StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' "

            vSql = "SELECT SUM(Qty) as Qty, Reference, Location, StkLoca " &
                "FROM m09JobSheetDet  where 1=1 and Status = 'P' " &
                 vSqlCon &
                "GROUP BY Reference,Location,StkLoca "

            Dim vRsTemp As New DataSet
            vRsTemp = cls00Connection.getDataSet(vSql)

            With vRsTemp
                For i = 0 To RowCount(vRsTemp) - 1
                    Call m14StockLocation_SET_QtyZWWO(Trim$(GetDsValue(vRsTemp, "Reference", i)), Trim$(GetDsValue(vRsTemp, "Location", i)), Trim$(GetDsValue(vRsTemp, "StkLoca", i)), Val(GetDsValue(vRsTemp, "Qty", i)), True)
                Next i
            End With

            vRsTemp.Clear()
            vRsTemp.Dispose()

            m14StockOnhand_QtyZWWO_JOBS_Recal = True
        Catch ex As Exception
            m14StockOnhand_QtyZWWO_JOBS_Recal = False
            Throw New Exception("<z14Stock.m14StockOnhand_QtyZWWO_JOBS_Recal> " & pStockID & " - " & pLocation & " - " & pStkLoca & ex.Message)
        End Try
    End Function

    Public Sub m14StockLocation_SET_QtyZWWO(ByVal pStockID As String,
                                   ByVal pLocation As String,
                                   ByVal pStkLoca As String,
                                   ByVal pQty As Double, ByVal pIsFromJobSheet As Boolean)
        Try
            Dim vSql As String = "", vSql1 As String = ""
            Dim vRsTemp As New DataSet

            'Modify the onhand qty
            vSql = "Select * from m14StockOnHand Where " &
                    "StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                    "Location = '" & cls00Regional.String_Filter(pLocation) & "' AND " &
                    "StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "'"
            vRsTemp = cls00Connection.getDataSet(vSql)

            If RowCount(vRsTemp) <= 0 Then
                Dim dsLength As New DataSet
                dsLength = pGetTableFields("m14StockOnhand", vpConnStr)
                vSql = "INSERT INTO m14StockOnhand (Location,StkLoca,StockID,QtyZWWO,CostValue,DateA) " &
                "Values ('" & Strings.Left(cls00Regional.String_Filter(pLocation), pGetFieldLength(dsLength, "Location")) & "', '" & Strings.Left(cls00Regional.String_Filter(pStkLoca), pGetFieldLength(dsLength, "StkLoca")) & "','" &
              Strings.Left(cls00Regional.String_Filter(pStockID), pGetFieldLength(dsLength, "StockID")) & "', " & pQty & "," & 0 & "," &
                "CONVERT(DATETIME,'" & Now & "', 103) )"

            Else
                If pIsFromJobSheet = True Then
                    vSql = "UPDATE m14StockOnHand Set QtyZWWO = QtyZWWO + " & pQty & " , isActivate = 1  WHERE " &
                    "StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                    "StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' AND " &
                    "Location = '" & cls00Regional.String_Filter(pLocation) & "'"
                Else
                    vSql = "UPDATE m14StockOnHand Set QtyZWWO = " & pQty & " , isActivate = 1  WHERE " &
                    "StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                    "StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' AND " &
                    "Location = '" & cls00Regional.String_Filter(pLocation) & "'"
                End If
            End If

            If vSql1 <> "" Then cls00Connection.UpdateData(vSql1)
            cls00Connection.UpdateData(vSql)

            vRsTemp.Clear()
            vRsTemp.Dispose()

        Catch ex As Exception
            Throw New Exception("<z14Stock.m14StockLocation_SET_QtyPOS> " & pStockID & " - " & pLocation & " - " & pStkLoca & ex.Message)
        End Try
    End Sub

    Public Function m14StockOnhand_Rebuild_Trans(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String) As Boolean
        Try
            m14StockOnhand_Rebuild_Trans = False
            Dim vRsTemp As New DataSet, pDate As String
            Dim LScon As String
            Dim avgcost As String = m14Stock_AvgCost(pStockID)


            LScon = " AND " &
                            "StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                            "Location = '" & cls00Regional.String_Filter(pLocation) & "' AND " &
                            "StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' "

            vRsTemp = cls00Connection.getDataSet("SELECT DateDiff FROM m14StockOnHand WHERE 1=1 " & LScon)
            pDate = ""
            If RowCount(vRsTemp) > 0 Then pDate = GetDsValue(vRsTemp, "DateDiff")
            If Not IsDate(pDate) Then Exit Function

            Call m14StockTrans_GRN(pStockID, pLocation, pStkLoca, pDate)
            Call m14StockTrans_GTN(pStockID, pLocation, pStkLoca, pDate)
            Call m14StockTrans_Sales(pStockID, pLocation, pStkLoca, pDate)
            Call m14StockTrans_Payable(pStockID, pLocation, pStkLoca, pDate)
            Call m14StockTrans_POS(pStockID, pLocation, pStkLoca, pDate)
            Call m14StockTrans_ZWWO(pStockID, pLocation, pStkLoca, pDate)
            Call m14StockTrans_JOB(pStockID, pLocation, pStkLoca, pDate)

            If vppSysEventLog = "Y" Then
                cls07Maintain.EventLog_Insert(vpStaffId, "STOCK", pStockID, "REBUILD", Now, 0, 0, 0, "", "AvgCost Old : " & avgcost & " / AvgCost New : " & m14Stock_AvgCost(pStockID), "")
            End If

            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            m14StockOnhand_Rebuild_Trans = False
            MsgBox("<z14Stock.m14StockOnhand_Rebuild_Trans> " & pStockID & " - " & pLocation & " - " & pStkLoca & ex.Message)
        End Try
    End Function
    'Generate Missing Transactions for 14GRN
    Public Sub m14StockTrans_GRN(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String,
                                      ByVal pDate As String)
        Try

            Dim strSql As String = "DELETE FROM m14StockTrans WHERE TrType='GRNT' "
            If pStockID <> "" Then
                strSql = strSql & " And StockID='" & cls00Regional.String_Filter(pStockID) & "'"
            End If

            If pLocation <> "" Then
                strSql = strSql & " And Location='" & cls00Regional.String_Filter(pLocation) & "'"
            End If

            If pStkLoca <> "" Then
                strSql = strSql & " And StkLoca='" & cls00Regional.String_Filter(pStkLoca) & "'"
            End If

            If IsDate(pDate) Then
                strSql = strSql & " And TrDate>CONVERT(DATE, '" & cls00Regional.String_Filter(pDate) & "', 103)"
            End If

            cls00Connection.UpdateData(strSql)

            Dim vSql As String, vDocRef As String

            vSql = "SELECT B.*, A.GrDate, A.CType, A.CCode, A.CName, A.StaffID, C.StockID AS StockEmpty, A.CURR, A.EXRATE " &
                   "FROM m14GRN A INNER JOIN m14GRNdet B ON A.GrNote = B.GrNote " &
                   "LEFT OUTER JOIN m14StockTrans C ON B.StockID = C.StockID AND B.Location = C.Location AND B.StkLoca = C.StkLoca AND B.GrNote = C.Refer " &
                   "WHERE 1=1 And A.Status='P' AND B.StockID = '" & cls00Regional.String_Filter(pStockID) & "'  And C.StockID Is Null" &
                   " AND B.Location= '" & cls00Regional.String_Filter(pLocation) & "' AND B.StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' "

            If IsDate(pDate) Then
                vSql = vSql & " AND A.GrDate > CONVERT(DateTime,'" & pDate & "',103) "
            End If

            Dim dsTmp As New DataSet
            dsTmp = cls00Connection.getDataSet(vSql)

            For i = 0 To RowCount(dsTmp) - 1
                vDocRef = cls00DocControl.DocControl_Add("STRN", 4, Format(Now, "yyyyMM"))
                'Insert Transaction
                Dim ExRate As Decimal = Val(GetDsValue(dsTmp, "EXRATE", i))
                If ExRate = 0 Then ExRate = 1
                Call cls14StockTrans.m14Stock_AddStockTransaction(GetDsValue(dsTmp, "stockid", i), GetDsValue(dsTmp, "Location", i), GetDsValue(dsTmp, "stkloca", i), "",
                                                  GetDsValue(dsTmp, "GrDate", i), "GRNT", "", GetDsValue(dsTmp, "CType", i), GetDsValue(dsTmp, "CCode", i),
                                                  GetDsValue(dsTmp, "CName", i), 0, Val(GetDsValue(dsTmp, "QtyIN", i)), Val(GetDsValue(dsTmp, "UnitPr", i)),
                                                  Val(GetDsValue(dsTmp, "Value", i)), Val(GetDsValue(dsTmp, "OUnitPr", i)), 0, Val(GetDsValue(dsTmp, "OUnitPr", i)), GetDsValue(dsTmp, "grnote", i), vDocRef, Val(m14Stock_Onhand(GetDsValue(dsTmp, "stockid", i))),
                                                  Val(m14Stock_AvgCost(GetDsValue(dsTmp, "stockid", i))), Val(m14Stock_AvgCost_NoACM(GetDsValue(dsTmp, "stockid", i))),
                                                  GetDsValue(dsTmp, "CURR", i), GetDsValue(dsTmp, "staffid", i), ExRate,
                                                  Val(GetDsValue(dsTmp, "OVALUE", i)), Val(GetDsValue(dsTmp, "VALUE", i)), Val(GetDsValue(dsTmp, "UnitPr", i)),
                                                  Val(GetDsValue(dsTmp, "DiscP", i)), "")
            Next i

            dsTmp.Clear()
            dsTmp.Dispose()

        Catch ex As Exception
            MsgBox("<z14Stock.m14StockTrans_GRN> " & pStockID & " - " & pLocation & " - " & pStkLoca & ex.Message)
        End Try
    End Sub
    'Generate Missing Transactions for 14GTN
    Public Sub m14StockTrans_GTN(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String,
                                      ByVal pDate As String)
        Try

            Dim strSql As String = "DELETE FROM m14StockTrans WHERE (TrType = 'GTOT' OR TrType = 'GTIN') "
            If pStockID <> "" Then
                strSql = strSql & " And StockID='" & cls00Regional.String_Filter(pStockID) & "'"
            End If

            If pLocation <> "" Then
                strSql = strSql & " And Location='" & cls00Regional.String_Filter(pLocation) & "'"
            End If

            If pStkLoca <> "" Then
                strSql = strSql & " And StkLoca='" & cls00Regional.String_Filter(pStkLoca) & "'"
            End If

            If IsDate(pDate) Then
                strSql = strSql & " And TrDate>CONVERT(DATE, '" & cls00Regional.String_Filter(pDate) & "', 103)"
            End If

            cls00Connection.UpdateData(strSql)

            Dim vSql As String, vDocRef As String

            vSql = "SELECT B.*, A.GtDate, A.StaffCode, C.StockID AS StockEmpty " &
                   "FROM m14GTN A INNER JOIN m14GTNdet B ON A.GtNote = B.GtNote " &
                   "LEFT OUTER JOIN m14StockTrans C ON B.StockID = C.StockID AND B.Location = C.Location AND B.StkLoca = C.StkLoca AND B.GtNote = C.Refer " &
                   "WHERE 1=1 And A.Status='P' AND B.StockID = '" & cls00Regional.String_Filter(pStockID) & "'  And C.StockID Is Null " &
                   "AND B.Location= '" & cls00Regional.String_Filter(pLocation) & "' AND B.StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' "

            If IsDate(pDate) Then
                vSql = vSql & " AND A.GtDate > CONVERT(DateTime,'" & pDate & "',103) "
            End If

            Dim dsTmp As New DataSet
            dsTmp = cls00Connection.getDataSet(vSql)

            For i = 0 To RowCount(dsTmp) - 1

                vDocRef = cls00DocControl.DocControl_Add("STRN", 4, Format(Now, "yyyyMM"))
                'Insert Transaction
                Call cls14StockTrans.m14Stock_AddStockTransaction(GetDsValue(dsTmp, "stockid", i), GetDsValue(dsTmp, "Location", i), GetDsValue(dsTmp, "stkloca", i),
                                                  "", GetDsValue(dsTmp, "GTDATE", i), "GTOT", "", "", "", "", Val(GetDsValue(dsTmp, "Qty", i)),
                                                  0, 0, 0, 0, 0, 0, GetDsValue(dsTmp, "gtnote", i), vDocRef, Val(m14Stock_Onhand(GetDsValue(dsTmp, "stockid", i))),
                                                  Val(m14Stock_AvgCost(GetDsValue(dsTmp, "stockid", i))), Val(m14Stock_AvgCost_NoACM(GetDsValue(dsTmp, "stockid", i))),
                                                  "", GetDsValue(dsTmp, "StaffCode", i))
            Next i


            dsTmp.Clear()
            vSql = "SELECT B.*, A.GtDate, A.StaffCode, A.STATUS " &
                   "FROM m14GTN A INNER JOIN m14GTNdet B ON A.GtNote = B.GtNote " &
                   "WHERE 1=1 And A.Status='P' AND B.StockID = '" & cls00Regional.String_Filter(pStockID) & "' " &
                   "AND B.Location2 = '" & cls00Regional.String_Filter(pLocation) & "' AND B.StkLoca2 = '" & cls00Regional.String_Filter(pStkLoca) & "' " &
                   "AND B.GtNote NOT IN (SELECT Refer FROM m14StockTrans WHERE StockID='" & cls00Regional.String_Filter(pStockID) & "' " &
                   "AND LOCATION = '" & cls00Regional.String_Filter(pLocation) & "' AND StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' " &
                   "AND TrType = 'GTIN') "


            If IsDate(pDate) Then
                vSql = vSql & " AND A.GtDate > CONVERT(DateTime,'" & pDate & "',103) "
            End If

            dsTmp = cls00Connection.getDataSet(vSql)

            For i = 0 To RowCount(dsTmp) - 1
                vDocRef = cls00DocControl.DocControl_Add("STRN", 4, Format(Now, "yyyyMM"))
                'Insert Transaction
                Call cls14StockTrans.m14Stock_AddStockTransaction(GetDsValue(dsTmp, "stockid", i), GetDsValue(dsTmp, "Location2", i), GetDsValue(dsTmp, "stkloca2", i),
                                                    "", GetDsValue(dsTmp, "GTDATE", i), "GTIN", "", "", "", "", 0, Val(GetDsValue(dsTmp, "Qty", i)),
                                                    0, 0, 0, 0, 0, GetDsValue(dsTmp, "gtnote", i), vDocRef, Val(m14Stock_Onhand(GetDsValue(dsTmp, "stockid", i))),
                                                    Val(m14Stock_AvgCost(GetDsValue(dsTmp, "stockid", i))), Val(m14Stock_AvgCost_NoACM(GetDsValue(dsTmp, "stockid", i))),
                                                    "", GetDsValue(dsTmp, "StaffCode", i))
            Next i
            dsTmp.Clear()
            dsTmp.Dispose()

        Catch ex As Exception
            MsgBox("<z14Stock.m14StockOnhand_Rebuild_Trans> " & pStockID & " - " & pLocation & " - " & pStkLoca & ex.Message)
        End Try
    End Sub
    'Generate Missing Transactions for 02Sales
    Public Sub m14StockTrans_Sales(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String, ByVal pDate As String)
        Try
            Dim lsStockID As New List(Of String)
            lsStockID.Add(pStockID)
            DeleteSTCKTrans(lsStockID, pLocation, pStkLoca, pDate)
            RebuildSTCKTrans(pStockID, pLocation, pStkLoca, pDate)
        Catch ex As Exception
            MsgBox("<z14Stock.m14StockTrans_Sales> " & pStockID & " - " & pLocation & " - " & pStkLoca & ex.Message)
        End Try
    End Sub
    Private Sub DeleteSTCKTrans(ByVal lsStockID As List(Of String), ByVal pLocation As String, ByVal pStkLoca As String, ByVal pDate As String)
        Dim strSql As String = "DELETE FROM m14StockTrans WHERE TrType='ARIN' "
        If lsStockID.Count > 0 Then
            strSql = strSql & " And StockID in ('" & String.Join("','", lsStockID) & "')"
        End If

        If pLocation <> "" Then
            strSql = strSql & " And Location='" & cls00Regional.String_Filter(pLocation) & "'"
        End If

        If pStkLoca <> "" Then
            strSql = strSql & " And StkLoca='" & cls00Regional.String_Filter(pStkLoca) & "'"
        End If

        If IsDate(pDate) Then
            strSql = strSql & " And TrDate>CONVERT(DATE, '" & cls00Regional.String_Filter(pDate) & "', 103)"
        End If
        cls00Connection.UpdateData(strSql)
    End Sub
    Private Function pGetAllKittingForStockID(pStockID As String) As IEnumerable(Of String)
        Dim strSql = "select RTRIM(StockID) StockID from m14kitting where KittingID = '" & cls00Regional.String_Filter(pStockID) & "' "
        Return (From row As DataRow In cls00Connection.getDataSet(strSql).Tables(0).AsEnumerable
                Where row("StockID") <> ""
                Select CStr(row("StockID"))).ToList
    End Function
    Private Sub RebuildSTCKTrans(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String, ByVal pDate As String)
        Dim vSql As String, vDocRef As String
        Dim filteredStock = cls00Regional.String_Filter(pStockID)
        If vppAutoDeductStock Then
            vSql = "SELECT AB.avgcost as ABavgcost , AB.CostValue as ABCostValue , AB.ValueBase as ABValueBase ,
                    AB.* ,  B.*, A.SalesDate, A.ContactType HContactType, A.CustCode HCustCode, A.CustName HCustName, A.StaffCode 
                    FROM m02SalesDetWhLoca AB Inner Join m02Sales A On AB.VoucherNumber = A.VoucherNumber 
                    INNER Join m02SalesDet B On AB.RefSQLID = B.Code  
                    LEFT OUTER JOIN m14StockTrans C On B.RefType = C.StockID And B.CostCode = C.Location And B.ItemCode = C.StkLoca And B.VoucherNumber = C.Refer 
                    WHERE 1=1 And A.PostStatus='P' AND B.SubCode='STCK' AND B.RefType = '" & filteredStock & "'  And C.StockID Is Null
                     AND AB.Location= '" & cls00Regional.String_Filter(pLocation) & "' AND AB.StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' "
        Else
            Dim strKittingStock = String.Join("','", pGetAllKittingForStockID(pStockID))

            If strKittingStock <> "" Then
                strKittingStock = ",'" & strKittingStock & "'"
            End If
            vSql = "SELECT B.*, A.SalesDate, A.ContactType HContactType, A.CustCode HCustCode, A.CustName HCustName, A.StaffCode 
                    FROM m02Sales A INNER JOIN m02SalesDet B ON A.VoucherNumber = B.VoucherNumber 
                    LEFT OUTER JOIN m14StockTrans C ON B.RefType = C.StockID AND B.CostCode = C.Location AND B.ItemCode = C.StkLoca AND B.VoucherNumber = C.Refer 
                    WHERE 1=1 And A.PostStatus='P' AND B.SubCode='STCK' AND B.RefType in('" & filteredStock & "' " & strKittingStock & " )  And C.StockID Is Null
                     AND B.CostCode= '" & cls00Regional.String_Filter(pLocation) & "' AND B.ItemCode = '" & cls00Regional.String_Filter(pStkLoca) & "'  "
        End If

        If IsDate(pDate) Then
            vSql = vSql & " AND A.SalesDate > CONVERT(DateTime,'" & pDate & "',103) "
        End If

        Dim dsTmp As New DataSet
        dsTmp = cls00Connection.getDataSet(vSql)

        For i = 0 To RowCount(dsTmp) - 1
            vDocRef = cls00DocControl.DocControl_Add("STRN", 4, Format(Now, "yyyyMM"))

            Dim ExRate As Decimal = Val(GetDsValue(dsTmp, "ExchangeRate", i))
            If ExRate = 0 Then ExRate = 1
            'Insert Transaction
            If vppAutoDeductStock Then
                Call cls14StockTrans.m14Stock_AddStockTransaction(GetDsValue(dsTmp, "StockID", i), GetDsValue(dsTmp, "Location", i), GetDsValue(dsTmp, "StkLoca", i),
                                               "", GetDsValue(dsTmp, "Salesdate", i), "ARIN", "", GetDsValue(dsTmp, "HContactType", i), GetDsValue(dsTmp, "HCustCode", i),
                                               GetDsValue(dsTmp, "HCustName", i), Val(GetDsValue(dsTmp, "QtyWHLoca", i)), 0, Val(GetDsValue(dsTmp, "ABavgcost", i)),
                                               Val(GetDsValue(dsTmp, "ABCostValue", i)), 0, Val(GetDsValue(dsTmp, "ABValueBase", i)), Val(GetDsValue(dsTmp, "UnitOriginal", i)), GetDsValue(dsTmp, "VoucherNumber", i),
                                               vDocRef, Val(m14Stock_Onhand(GetDsValue(dsTmp, "RefType", i))),
                                               Val(m14Stock_AvgCost(GetDsValue(dsTmp, "RefType", i))), Val(m14Stock_AvgCost_NoACM(GetDsValue(dsTmp, "RefType", i))),
                                               GetDsValue(dsTmp, "Currency", i), GetDsValue(dsTmp, "StaffCode", i), ExRate,
                                               Val(GetDsValue(dsTmp, "ValueOriginal", i)), Val(GetDsValue(dsTmp, "ValueBase", i)), Val(GetDsValue(dsTmp, "UnitBase", i)),
                                               Val(GetDsValue(dsTmp, "DiscP", i)), "")
            Else
                Dim kitTotalCost, kitValue, qty, avgCost, costValue, unitOriginal, valueBase As Decimal
                Dim subTrType = ""
                qty = Val(GetDsValue(dsTmp, "Quantity", i))
                avgCost = Val(GetDsValue(dsTmp, "avgcost", i))
                costValue = Val(GetDsValue(dsTmp, "CostValue", i))
                unitOriginal = Val(GetDsValue(dsTmp, "UnitOriginal", i))
                valueBase = Val(GetDsValue(dsTmp, "ValueBase", i))

                If Trim(GetDsValue(dsTmp, "RefType", i)).ToUpper <> Trim(pStockID).ToUpper Then
                    If Not m14Stock_IsKitting(GetDsValue(dsTmp, "RefType", i)) Then Continue For
                    Using dsKit = cls00Connection.getDataSet("SELECT A.KittingID, A.StockID, A.DeductQty, B.AvgCost FROM 
                                        m14Kitting A Inner Join m14Stock B On A.KittingID=B.StockID 
                                        WHERE A.StockID='" & GetDsValue(dsTmp, "RefType", i) & "' And KittingID='" & filteredStock & "' ")
                        If RowCount(dsKit) > 0 Then
                            avgCost = Val(GetDsValue(dsKit, "AvgCost"))
                            qty = Val(GetDsValue(dsTmp, "Quantity", i)) * Format2Value(GetDsValue(dsKit, "DeductQty"))
                            costValue = qty * avgCost
                            vDocRef = "KIT ID: " & GetDsValue(dsTmp, "RefType", i) & "  Qty: " & (GetDsValue(dsTmp, "Quantity", i))
                            kitTotalCost = m14Kitting_TotalCost(GetDsValue(dsTmp, "RefType", i))
                            unitOriginal = 0
                            kitValue = Val(GetDsValue(dsTmp, "ValueBase", i))
                            If kitTotalCost <> 0 Then
                                kitValue = Val(GetDsValue(dsTmp, "ValueBase", i)) * Val(GetDsValue(dsKit, "DeductQty")) * Val(GetDsValue(dsTmp, "AvgCost")) / kitTotalCost
                            End If
                            subTrType = "KIT"
                        End If
                    End Using
                End If
                Call cls14StockTrans.m14Stock_AddStockTransaction(pStockID, GetDsValue(dsTmp, "CostCode", i), GetDsValue(dsTmp, "ItemCode", i),
                                                  "", GetDsValue(dsTmp, "Salesdate", i), "ARIN", subTrType, GetDsValue(dsTmp, "HContactType", i), GetDsValue(dsTmp, "HCustCode", i),
                                                  GetDsValue(dsTmp, "HCustName", i),
                                                  qty, 0,
                                                  avgCost,
                                                  costValue,
                                                  0,
                                                  kitValue,
                                                  Val(GetDsValue(dsTmp, "UnitOriginal", i)),
                                                  GetDsValue(dsTmp, "VoucherNumber", i),
                                                  vDocRef, Val(m14Stock_Onhand(pStockID)),
                                                  Val(m14Stock_AvgCost(pStockID)),
                                                  Val(m14Stock_AvgCost_NoACM(pStockID)),
                                                  GetDsValue(dsTmp, "Currency", i), GetDsValue(dsTmp, "StaffCode", i), ExRate,
                                                  Val(GetDsValue(dsTmp, "ValueOriginal", i)), Val(GetDsValue(dsTmp, "ValueBase", i)), Val(GetDsValue(dsTmp, "UnitBase", i)),
                                                  Val(GetDsValue(dsTmp, "DiscP", i)), "")
            End If
        Next i
        dsTmp.Clear()
        dsTmp.Dispose()
    End Sub
    'Generate Missing Transactions for 02Payable
    Public Sub m14StockTrans_Payable(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String,
                                      ByVal pDate As String)
        Try

            Dim strSql As String = "DELETE FROM m14StockTrans WHERE TrType='APIN' "
            If pStockID <> "" Then
                strSql = strSql & " And StockID='" & cls00Regional.String_Filter(pStockID) & "'"
            End If

            If pLocation <> "" Then
                strSql = strSql & " And Location='" & cls00Regional.String_Filter(pLocation) & "'"
            End If

            If pStkLoca <> "" Then
                strSql = strSql & " And StkLoca='" & cls00Regional.String_Filter(pStkLoca) & "'"
            End If

            If IsDate(pDate) Then
                strSql = strSql & " And TrDate>CONVERT(DATE, '" & cls00Regional.String_Filter(pDate) & "', 103)"
            End If

            cls00Connection.UpdateData(strSql)

            Dim vSql As String, vDocRef As String

            vSql = "SELECT B.*, A.SalesDate, A.ContactType, A.CustCode, A.CustName, A.StaffCode " &
                   "FROM m02Payable A INNER JOIN m02PayableDet B ON A.VoucherNumber = B.VoucherNumber " &
                   "LEFT OUTER JOIN m14StockTrans C ON B.RefType = C.StockID AND B.CostCode = C.Location AND B.ItemCode = C.StkLoca AND B.VoucherNumber = C.Refer " &
                   "WHERE 1=1 And A.PostStatus='P' AND B.SubCode='STCK' AND B.RefType = '" & cls00Regional.String_Filter(pStockID) & "'  And C.StockID Is Null" &
                   " AND B.CostCode= '" & cls00Regional.String_Filter(pLocation) & "' AND B.ItemCode = '" & cls00Regional.String_Filter(pStkLoca) & "' "

            If IsDate(pDate) Then
                vSql = vSql & " AND A.SalesDate > CONVERT(DateTime,'" & pDate & "',103) "
            End If

            Dim dsTmp As New DataSet
            dsTmp = cls00Connection.getDataSet(vSql)

            For I = 0 To RowCount(dsTmp) - 1
                vDocRef = cls00DocControl.DocControl_Add("STRN", 4, Format(Now, "yyyyMM"))

                Dim ExRate As Decimal = Val(GetDsValue(dsTmp, "ExchangeRate", I))
                If ExRate = 0 Then ExRate = 1
                'Insert Transaction
                Call cls14StockTrans.m14Stock_AddStockTransaction(GetDsValue(dsTmp, "RefType", I), GetDsValue(dsTmp, "CostCode", I), GetDsValue(dsTmp, "ItemCode", I),
                                                  "", GetDsValue(dsTmp, "Salesdate", I), "APIN", "", GetDsValue(dsTmp, "ContactType", I),
                                                  GetDsValue(dsTmp, "CustCode", I), GetDsValue(dsTmp, "CustName", I), 0, Val(GetDsValue(dsTmp, "Quantity", I)),
                                                  cls00Regional.Number_Round(Val(GetDsValue(dsTmp, "UnitBase", I) & "") * Val(1 - Val(GetDsValue(dsTmp, "DiscP", I) & "") / 100), 2),
                                                  Val(GetDsValue(dsTmp, "ValueBase", I)), Val(GetDsValue(dsTmp, "UnitOriginal", I)), 0, Val(GetDsValue(dsTmp, "UnitOriginal", I)), GetDsValue(dsTmp, "VoucherNumber", I), vDocRef,
                                                  Val(m14Stock_Onhand(GetDsValue(dsTmp, "RefType", I))), Val(m14Stock_AvgCost(GetDsValue(dsTmp, "RefType", I))),
                                                  Val(m14Stock_AvgCost_NoACM(GetDsValue(dsTmp, "RefType", I))), "", GetDsValue(dsTmp, "StaffCode", I), ExRate,
                                                  Val(GetDsValue(dsTmp, "ValueOriginal", I)), Val(GetDsValue(dsTmp, "ValueBase", I)), Val(GetDsValue(dsTmp, "UnitBase", I)),
                                                  Val(GetDsValue(dsTmp, "DiscP", I)), "")
            Next I
            dsTmp.Clear()
            dsTmp.Dispose()

        Catch ex As Exception
            MsgBox("<z14Stock.m14StockTrans_Payable> " & pStockID & " - " & pLocation & " - " & pStkLoca & ex.Message)
        End Try
    End Sub
    'Generate Missing Transactions for 02POSSales
    Public Sub m14StockTrans_POS(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String,
                                      ByVal pDate As String)
        Try

            Dim strSql As String = "DELETE FROM m14StockTrans WHERE TrType='ZPOS' "
            If pStockID <> "" Then
                strSql = strSql & " And StockID='" & cls00Regional.String_Filter(pStockID) & "'"
            End If

            If pLocation <> "" Then
                strSql = strSql & " And Location='" & cls00Regional.String_Filter(pLocation) & "'"
            End If

            If pStkLoca <> "" Then
                strSql = strSql & " And StkLoca='" & cls00Regional.String_Filter(pStkLoca) & "'"
            End If

            If IsDate(pDate) Then
                strSql = strSql & " And TrDate>CONVERT(DATE, '" & cls00Regional.String_Filter(pDate) & "', 103)"
            End If

            cls00Connection.UpdateData(strSql)

            Dim vSql As String, vDocRef As String

            vSql = "SELECT B.*, A.Location, A.SalesDate, A.CustID, A.StaffID " &
                   "FROM m02POSSales A INNER JOIN m02POSSalesDet B ON A.SalesNo = B.SalesNo " &
                   "LEFT OUTER JOIN m14StockTrans C ON B.RefType = C.StockID AND A.Location = C.Location AND A.Location = C.StkLoca AND B.SalesNo = C.Refer " &
                   "WHERE 1=1 And A.Status='P' AND B.SubCode='STCK' AND B.RefType = '" & cls00Regional.String_Filter(pStockID) & "'  And C.StockID Is Null" &
                   " AND A.Location= '" & cls00Regional.String_Filter(pLocation) & "' AND A.Location = '" & cls00Regional.String_Filter(pStkLoca) & "' "

            If IsDate(pDate) Then
                vSql = vSql & " AND A.SalesDate > CONVERT(DateTime,'" & pDate & "',103) "
            End If

            Dim dsTmp As New DataSet
            dsTmp = cls00Connection.getDataSet(vSql)

            For i = 0 To RowCount(dsTmp) - 1
                vDocRef = cls00DocControl.DocControl_Add("STRN", 4, Format(Now, "yyyyMM"))
                'Insert Transaction
                Call cls14StockTrans.m14Stock_AddStockTransaction(GetDsValue(dsTmp, "RefType", i), GetDsValue(dsTmp, "Location", i), GetDsValue(dsTmp, "Location", i), "",
                                                    GetDsValue(dsTmp, "Salesdate", i), "ZPOS", "", "", GetDsValue(dsTmp, "CustID", i), GetDsValue(dsTmp, "CustID", i),
                                                    Val(GetDsValue(dsTmp, "Quantity", i)), 0, m14Stock_AvgCost(GetDsValue(dsTmp, "RefType", i)),
                                                    m14Stock_AvgCost(GetDsValue(dsTmp, "RefType", i)) * Val(GetDsValue(dsTmp, "Quantity", i)),
                                                    Val(GetDsValue(dsTmp, "UnitValue", i)), Val(GetDsValue(dsTmp, "AppliedValue", i)),
                                                    0, GetDsValue(dsTmp, "SalesNo", i), vDocRef, Val(m14Stock_Onhand(GetDsValue(dsTmp, "RefType", i))),
                                                    Val(m14Stock_AvgCost(GetDsValue(dsTmp, "RefType", i))), Val(m14Stock_AvgCost_NoACM(GetDsValue(dsTmp, "RefType", i))),
                                                    "", GetDsValue(dsTmp, "staffid", i))
            Next i

            dsTmp.Clear()
            dsTmp.Dispose()

        Catch ex As Exception
            MsgBox("<z14Stock.m14StockTrans_POS> " & pStockID & " - " & pLocation & " - " & pStkLoca & ex.Message)
        End Try
    End Sub

    Public Sub m14StockTrans_ZWWO(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String,
                                  ByVal pDate As String)
        Try

            Dim strSql As String = "DELETE FROM m14StockTrans WHERE TrType='ZWWO' "
            If pStockID <> "" Then
                strSql = strSql & " And StockID='" & cls00Regional.String_Filter(pStockID) & "'"
            End If

            If pLocation <> "" Then
                strSql = strSql & " And Location='" & cls00Regional.String_Filter(pLocation) & "'"
            End If

            If pStkLoca <> "" Then
                strSql = strSql & " And StkLoca='" & cls00Regional.String_Filter(pStkLoca) & "'"
            End If

            If IsDate(pDate) Then
                strSql = strSql & " And TrDate>CONVERT(DATE, '" & cls00Regional.String_Filter(pDate) & "', 103)"
            End If

            cls00Connection.UpdateData(strSql)

            Dim vSql As String, vSqlCon As String, vDocRef As String

            vSqlCon = " AND A.Reference = '" & cls00Regional.String_Filter(pStockID) & "'  AND A.Type = 'STCK' " &
                    "   AND A.Location= '" & cls00Regional.String_Filter(pLocation) & "' AND A.StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' "

            If IsDate(pDate) Then
                vSqlCon = vSqlCon & " AND ((A.ActionDate > CONVERT(DateTime,'" & pDate & "',103) and A.UpdateReverseDate is null ) or (A.UpdateReverseDate > CONVERT(DateTime,'" & pDate & "',103) and A.UpdateReverseDate is not null)) "
            End If

            vSql = "SELECT A.*, B.ClientType, B.ClientID, B.ClientName, B.STAFFID FROM m19VehLabourPart A INNER JOIN m19WorkOrder B ON A.WorkOrderID=B.WorkOrderID where 1=1 and A.Status = 'P' " &
                 vSqlCon

            Dim dsTmp As New DataSet
            dsTmp = cls00Connection.getDataSet(vSql)

            For i = 0 To RowCount(dsTmp) - 1
                vDocRef = cls00DocControl.DocControl_Add("STRN", 4, Format(Now, "yyyyMM"))
                Dim LNqtyBal As Double, LNavgCost As Double, LNavgCost_NoACM As Double, LAvgCost As Double = 0, LCostValue As Double = 0
                Dim dsStock As New DataSet
                dsStock = cls00Connection.getDataSet("select ONHAND,COSTVALUE,AVGCOST from m14stock where STOCKID='" & cls00Regional.String_Filter(GetDsValue(dsTmp, "Reference", i)) & "'")
                If RowCount(dsStock) > 0 Then
                    If Val(GetDsValue(dsStock, "ONHAND")) = 0 Then
                        LCostValue = 0
                    Else
                        LCostValue = (Val(GetDsValue(dsStock, "COSTVALUE")) / Val(GetDsValue(dsStock, "ONHAND"))) * Val(GetDsValue(dsTmp, "Quantity", i))
                    End If
                    LAvgCost = Val(GetDsValue(dsStock, "AVGCOST"))
                End If

                dsStock.Clear()
                dsStock.Dispose()

                LNqtyBal = cls14Stock.m14Stock_Onhand(Trim$(GetDsValue(dsTmp, "Reference", i)))
                LNavgCost = cls14Stock.m14Stock_AvgCost(Trim$(GetDsValue(dsTmp, "Reference", i)))
                LNavgCost_NoACM = cls14Stock.m14Stock_AvgCost_NoACM(Trim$(GetDsValue(dsTmp, "Reference", i)))
                LAvgCost = cls14Stock.m14Stock_AvgCost(GetDsValue(dsTmp, "Reference", i))

                Call cls14StockTrans.m14Stock_AddStockTransaction(GetDsValue(dsTmp, "Reference", i), GetDsValue(dsTmp, "LOCATION", i), GetDsValue(dsTmp, "StkLoca", i),
                                             "", GetDsValue(dsTmp, "UpdateReverseDate", i), "ZWWO", "", GetDsValue(dsTmp, "ClientType", i), GetDsValue(dsTmp, "ClientID", i),
                                             GetDsValue(dsTmp, "ClientName", i), Val(GetDsValue(dsTmp, "Quantity", i)), 0, LAvgCost,
                                             LCostValue, 0, Val(GetDsValue(dsTmp, "UNITPRICE", i)), 0, GetDsValue(dsTmp, "WorkOrderID", i),
                                             vDocRef, LNqtyBal, LNavgCost, LNavgCost_NoACM, "", GetDsValue(dsTmp, "STAFFID", i))

            Next

            dsTmp.Clear()
            dsTmp.Dispose()

        Catch ex As Exception
            MsgBox("<z14Stock.m14StockTrans_ZWWO> " & pStockID & " - " & pLocation & " - " & pStkLoca & ex.Message)
        End Try
    End Sub

    Public Sub m14StockTrans_JOB(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String,
                                  ByVal pDate As String)
        Try

            Dim strSql As String = "DELETE FROM m14StockTrans WHERE TrType='JOBS' "
            If pStockID <> "" Then
                strSql = strSql & " And StockID='" & cls00Regional.String_Filter(pStockID) & "'"
            End If

            If pLocation <> "" Then
                strSql = strSql & " And Location='" & cls00Regional.String_Filter(pLocation) & "'"
            End If

            If pStkLoca <> "" Then
                strSql = strSql & " And StkLoca='" & cls00Regional.String_Filter(pStkLoca) & "'"
            End If

            If IsDate(pDate) Then
                strSql = strSql & " And TrDate>CONVERT(DATE, '" & cls00Regional.String_Filter(pDate) & "', 103)"
            End If

            cls00Connection.UpdateData(strSql)

            Dim vSql As String, vSqlCon As String, vDocRef As String

            vSqlCon = " AND A.Reference = '" & cls00Regional.String_Filter(pStockID) & "'  AND A.SubCode = 'STCK' " &
                    "   AND A.Location= '" & cls00Regional.String_Filter(pLocation) & "' AND A.StkLoca = '" &
                                             cls00Regional.String_Filter(pStkLoca) & "' "

            If IsDate(pDate) Then
                vSqlCon = vSqlCon & " AND A.LastAddEditDate > CONVERT(DateTime,'" & pDate & "',103)   "
            End If

            vSql = "SELECT A.*, A.LastAddEditStaff as STAFFID , B.CustCode , B.CustName ,B.ContactType FROM m09JobSheetDet A  Inner Join m09JobSheet B 
                    on A.JobSheetNo = B.JobSheetNo 
                    where 1=1 and A.Status = 'P' " &
                 vSqlCon

            Dim dsTmp As New DataSet
            dsTmp = cls00Connection.getDataSet(vSql)

            For i = 0 To RowCount(dsTmp) - 1
                vDocRef = cls00DocControl.DocControl_Add("STRN", 4, Format(Now, "yyyyMM"))

                Dim LNqtyBal As Double, LNavgCost As Double, LNavgCost_NoACM As Double, LAvgCost As Double = 0, LCostValue As Double = 0
                Dim dsStock As New DataSet

                dsStock.Clear()
                dsStock.Dispose()

                LNqtyBal = cls14Stock.m14Stock_Onhand(Trim$(GetDsValue(dsTmp, "Reference", i)))
                LNavgCost = cls14Stock.m14Stock_AvgCost(Trim$(GetDsValue(dsTmp, "Reference", i)))
                LNavgCost_NoACM = cls14Stock.m14Stock_AvgCost_NoACM(Trim$(GetDsValue(dsTmp, "Reference", i)))
                LAvgCost = cls14Stock.m14Stock_AvgCost(GetDsValue(dsTmp, "Reference", i))

                Call cls14StockTrans.m14Stock_AddStockTransaction(GetDsValue(dsTmp, "Reference", i), GetDsValue(dsTmp, "LOCATION", i),
                                                                  GetDsValue(dsTmp, "StkLoca", i),
                                             "", GetDsValue(dsTmp, "LastAddEditDate", i), "JOBS", "", GetDsValue(dsTmp, "ContactType", i),
                                             GetDsValue(dsTmp, "CustCode", i),
                                             GetDsValue(dsTmp, "CustName", i), Val(GetDsValue(dsTmp, "Qty", i)), 0, LAvgCost,
                                             LCostValue, 0, Val(GetDsValue(dsTmp, "UNITCOST", i)), 0, GetDsValue(dsTmp, "JobSheetNo", i),
                                             vDocRef, LNqtyBal, LNavgCost, LNavgCost_NoACM, "", GetDsValue(dsTmp, "STAFFID", i))

            Next

            dsTmp.Clear()
            dsTmp.Dispose()

        Catch ex As Exception
            MsgBox("<z14Stock.m14StockTrans_ZWWO> " & pStockID & " - " & pLocation & " - " & pStkLoca & ex.Message)
        End Try
    End Sub


    Public Function m14Location_Exist(ByVal Location As String) As Boolean
        Try
            Dim vSql As String
            Dim vRsTemp As New DataSet

            vSql = "SELECT * FROM m14location WHERE location = '" & cls00Regional.String_Filter(Location) & "' "
            vRsTemp = cls00Connection.getDataSet(vSql)

            If RowCount(vRsTemp) <= 0 Then
                m14Location_Exist = False
            Else
                m14Location_Exist = True
            End If
            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            m14Location_Exist = False
            MsgBox("<z14Stock.m14Location_Exist> " & ex.Message)
        End Try
    End Function

    Public Function m14Stock_UniqueID(ByVal pStockID As String) As String   ' Y or N
        Return cls00Common.pGetFiledValue("m14Stock", "UniqueID", "StockID", pStockID, vpConnStr)
    End Function

    Public Function m14Stock_BOM(ByVal pStockID As String) As String   ' Y or N
        Return cls00Common.pGetFiledValue("m14Stock", "KITID", "StockID", pStockID, vpConnStr)
    End Function

    'finish
    Public Sub Update_GRN(ByVal pRsHeader As DataSet, ByVal pRsDetail As DataSet, ByVal i As Integer, ByVal pAction As String)
        Try
            Dim vSql As String, vModuleX As String, vUpdateDesc As String
            Dim LNtrid As Double
            Dim vRsTemp As New DataSet

            With pRsDetail
                'SubCode PROJ - Update ProjTrans, SubCode STCK - Update StkTrans
                Select Case GetDsValue(pRsDetail, "subcode", i)
                    Case "PROJ"
                        Select Case pAction
                            Case "U"
                                vModuleX = "OTHR"
                                vUpdateDesc = Strings.Left(GetDsValue(pRsHeader, "CName"), 20) & " " & GetDsValue(pRsDetail, "Descrip1", i)
                                Call cls12Project.ProjectTrans_Add(GetDsValue(pRsDetail, "stockid", i), GetDsValue(pRsDetail, "stkloca", i), GetDsValue(pRsDetail, "Location", i),
                                    GetDsValue(pRsHeader, "GlPeriod"), GetDsValue(pRsHeader, "ClPeriod"), vModuleX,
                                    GetDsValue(pRsHeader, "GrDate"), GetDsValue(pRsDetail, "grnote", i), GetDsValue(pRsDetail, "SubType", i),
                                    GetDsValue(pRsHeader, "CType"), GetDsValue(pRsHeader, "CCode"), vUpdateDesc,
                                    GetDsValue(pRsDetail, "oUnitMs", i), Val(GetDsValue(pRsDetail, "QtyIN", i)), Val(GetDsValue(pRsDetail, "Value", i)), , , "GRNT", GetDsValue(pRsDetail, "code", i))

                                If GetDsValue(pRsDetail, "ItemSubCode", i) = "STCK" Then
                                    'Call function to Insert record into m14StckProjOnHand
                                    Call m14StckProjOnHand(GetDsValue(pRsDetail, "stkloca", i), GetDsValue(pRsHeader, "Location"),
                                        GetDsValue(pRsHeader, "stkloca"), GetDsValue(pRsDetail, "stockid", i), Val(GetDsValue(pRsDetail, "QtyIN", i)))
                                End If
                            Case "R"
                                Call cls12Project.ProjectTrans_Delete(GetDsValue(pRsDetail, "grnote", i))

                                If GetDsValue(pRsDetail, "ItemSubCode", i) = "STCK" Then
                                    'Call function to Delete record from m14StckProjOnHand
                                    Call m14StckProjOnHand(GetDsValue(pRsDetail, "stkloca", i), GetDsValue(pRsHeader, "Location"),
                                        GetDsValue(pRsHeader, "stkloca"), GetDsValue(pRsDetail, "stockid", i), -Val(GetDsValue(pRsDetail, "QtyIN", i)))
                                End If
                        End Select
                    Case "STCK"
                        Dim avgCost As Decimal = cls14Stock.m14Stock_AvgCost(GetDsValue(pRsDetail, "stockid", i))

                        If pAction = "U" Then
                            If GetDsValue(pRsDetail, "PoNo", i) & "" <> "" Then
                                'Recal On Order
                                Call m14Stock_OnOrder_Recal(Trim$(GetDsValue(pRsDetail, "stockid", i)))

                                'Recal PO -- Quantity IN
                                Call cls02Po.m02Po_QuantityIn_Recal(GetDsValue(pRsDetail, "PoNo", i), Trim$(GetDsValue(pRsDetail, "stockid", i)),
                                                                    Val(GetDsValue(pRsDetail, "POCODE", i)))
                                Call cls02Po.m02PoMatrix_QuantityIn_Recal(GetDsValue(pRsDetail, "PoNo", i), Val(GetDsValue(pRsDetail, "MatrixCode", i)))
                            End If
                            If GetDsValue(pRsHeader, "Type") <> "RETN" Then
                                Call m14GRNUpdateForeignCurr(GetDsValue(pRsDetail, "stockid", i))
                            End If
                            'Add OnHand and CostValue
                            Dim dsCheckMoreThanOneDetail As DataSet = cls00Connection.getDataSet("SELECT *,'UPDATE' AS pAction FROM m14GrnDet WHERE GRNOTE='" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "GRNOTE", i)) & "' " &
                                                                                                 "AND STOCKID='" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "stockid", i)) & "' ")
                            Dim LNavgCost As Decimal
                            If GetDsValue(pRsHeader, "Type") = "RETN" Then
                                If GetDsValue(pRsDetail, "UnitPr", i) = 0 Then
                                    LNavgCost = m14Stock_AvgCost(Trim$(GetDsValue(pRsDetail, "stockid", i)))
                                Else LNavgCost = GetDsValue(pRsDetail, "UnitPr", i)
                                End If
                            End If

                            Call m14StockLocation_OnHand(Trim$(GetDsValue(pRsDetail, "stockid", i)), GetDsValue(pRsDetail, "Location", i), GetDsValue(pRsDetail, "stkloca", i),
                                Val(GetDsValue(pRsDetail, "Value", i)) + Val(GetDsValue(pRsDetail, "AddVal", i)) + Val(GetDsValue(pRsDetail, "ManualAddValue", i)),
                                Val(GetDsValue(pRsDetail, "QtyIN", i)), dsCheckMoreThanOneDetail, True, , , GetDsValue(pRsHeader, "GrDate"),
                                Val(GetDsValue(pRsDetail, "Value", i)))

                            'Amend SQL cmd. Originally, prog set "UnitPr" amt to LSTVICURR field _
                            'for the Stock when UPDATE, in fact, it should be "oUnitPr" amt instead UnitPr to update to _
                            'LSTVICURR for the Stock.
                            'Update Last Vendor Invoice Fields in Stock Master
                            vSql = "UPDATE m14Stock SET LSTVIINV = '" & GetDsValue(pRsHeader, "grnote") & "', " &
                                    "LSTVIDT = CONVERT(DATETIME, '" & GetDsValue(pRsHeader, "GrDate") & "',103), " &
                                    "LSTVICURR = '" & GetDsValue(pRsHeader, "CURR") & "', " &
                                    "LSTVICST = " & Val(GetDsValue(pRsDetail, "OUnitPr", i)) &
                                    " WHERE StockID = '" & cls00Regional.String_Filter(Trim$(GetDsValue(pRsDetail, "stockid", i))) & "'"
                            cls00Connection.UpdateData(vSql)

                            Dim vDocRef As String, LNunitpr As Double,
                                LNavgCost_NoACM As Double, LNqtyBal As Double
                            vDocRef = cls00DocControl.DocControl_Add("STRN", 4, Format(Now, "yyyyMM"))
                            If Val(GetDsValue(pRsDetail, "QtyIN", i)) = 0 Then
                                LNunitpr = Val(GetDsValue(pRsDetail, "UnitPr", i))
                                LNunitpr = (100 - Val(GetDsValue(pRsDetail, "DiscP", i))) / 100 * LNunitpr
                            Else
                                LNunitpr = (Val(GetDsValue(pRsDetail, "Value", i)) + Val(GetDsValue(pRsDetail, "AddVal", i))) / Val(GetDsValue(pRsDetail, "QtyIN", i))
                            End If
                            'Get AvgCost & AvgCost_NoACM to store into m14StockTrans by Amend vSql on "Insert Transaction" command below
                            LNqtyBal = m14Stock_Onhand(Trim$(GetDsValue(pRsDetail, "stockid", i)))
                            If GetDsValue(pRsHeader, "Type") <> "RETN" Then
                                LNavgCost = m14Stock_AvgCost(Trim$(GetDsValue(pRsDetail, "stockid", i)))
                            End If
                            LNavgCost_NoACM = m14Stock_AvgCost_NoACM(Trim$(GetDsValue(pRsDetail, "stockid", i)))

                            'Insert Transaction
                            Call cls14StockTrans.m14Stock_AddStockTransaction(GetDsValue(pRsDetail, "stockid", i), GetDsValue(pRsDetail, "Location", i), GetDsValue(pRsDetail, "stkloca", i),
                                                              "", GetDsValue(pRsHeader, "GrDate"), "GRNT", "", GetDsValue(pRsHeader, "CType"), GetDsValue(pRsHeader, "CCode"),
                                                              GetDsValue(pRsHeader, "CName"), 0, Val(GetDsValue(pRsDetail, "QtyIN", i)), LNunitpr,
                                                              Val(GetDsValue(pRsDetail, "Value", i)) + Val(GetDsValue(pRsDetail, "AddVal", i)), 0, 0,
                                                              GetDsValue(pRsDetail, "OUnitPr", i), GetDsValue(pRsHeader, "grnote"), vDocRef, LNqtyBal,
                                                              LNavgCost, LNavgCost_NoACM, GetDsValue(pRsHeader, "Curr"), GetDsValue(pRsHeader, "staffid"),
                                                              Format2Value(GetDsValue(pRsHeader, "exrate")), Format2Value(GetDsValue(pRsDetail, "OUnitpr", i)), Format2Value(GetDsValue(pRsDetail, "Value", i)),
                                                               Format2Value(GetDsValue(pRsDetail, "Unitpr", i)), Format2Value(GetDsValue(pRsDetail, "DiscP", i)), GetDsValue(pRsDetail, "PONO", i))

                            If cls14Stock.m14GRNdet_UniqueID_Exist(GetDsValue(pRsDetail, "grnote", i), GetDsValue(pRsDetail, "stockid", i)) = True Then
                                Dim LStype As String
                                If GetDsValue(pRsHeader, "Type") = "RECV" Then
                                    vSql = "SELECT * FROM m14GRNDetItem " _
                                         & "WHERE StockID = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "stockid", i)) & "' " _
                                         & "AND GrNote = '" & GetDsValue(pRsDetail, "grnote", i) & "" & "' "
                                    vRsTemp = cls00Connection.getDataSet(vSql)

                                    With vRsTemp
                                        If RowCount(vRsTemp) > 0 Then
                                            For ii = 0 To RowCount(vRsTemp) - 1
                                                Dim dblStockItemCode As Decimal = 0
                                                dblStockItemCode = Val(cls00Common.pGetValueBySQL("select code from m14StockItem where 1=1 " &
                                                                                              " and IDNO='" & GetDsValue(vRsTemp, "IDNO", ii) & "' " &
                                                                                              " and stockid='" & GetDsValue(pRsDetail, "stockid", i) & "' ", "code", vpConnStr))

                                                If dblStockItemCode > 0 Then
                                                    vSql = "UPDATE m14StockItem SET LastAddEditDate=GETDATE(), Status = 'O',InSource='GRN',InRef='" & GetDsValue(vRsTemp, "grnote", ii) & "', " _
                                                         & "InCost='" & GetDsValue(pRsDetail, "UNITPR", i) & "',InDate=CONVERT(DATETIME,'" & GetDsValue(pRsHeader, "GrDate") & "', 103), OutSource='', " _
                                                         & "Location='" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "Location", i)) & "',StkLoca='" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "StkLoca", i)) & "', " _
                                                         & "LastAddEditStaff='" & cls00Regional.String_Filter(vpStaffId) & "', LastAddEditDate=GetDate() " _
                                                         & "WHERE StockID = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "stockid", i)) & "' " _
                                                         & "AND IDNo = '" & GetDsValue(vRsTemp, "IDNO", ii) & "" & "' "
                                                Else
                                                    vSql = "INSERT INTO m14StockItem (IDNo,StockID,Status,Location,StkLoca," &
                                                        "EntryDate,StaffID,InSource,InRef,InCost,InDate,CertificateNo,CertExpiry) " &
                                                        "SELECT B.IDNo,A.StockID,'O',A.Location,A.StkLoca, " &
                                                        "CONVERT(DATETIME,'" & GetDsValue(pRsHeader, "GrDate") & "', 103), " &
                                                        "'" & cls00Regional.String_Filter(GetDsValue(pRsHeader, "staffid")) & "', " &
                                                        "'GRNT', A.GrNote,A.UnitPr,CONVERT(DATETIME,'" & GetDsValue(pRsHeader, "GrDate") & "', 103), " &
                                                        "B.CertificateNo,B.CertExpiry  " &
                                                        "FROM m14GRNdet A, m14GRNdetItem B WHERE " &
                                                        "A.GrNote = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "grnote", i)) & "' AND " &
                                                        "A.StockID = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "stockid", i)) & "' AND " &
                                                        "A.GrNote = B.GrNote AND " &
                                                        "A.StockID = B.StockID " &
                                                        " and B.code=" & Val(GetDsValue(vRsTemp, "code", ii))
                                                End If

                                                cls00Connection.UpdateData(vSql)
                                            Next ii
                                        End If
                                    End With
                                    'Add in "Location" & "StkLoca" in INSERT statement
                                    LStype = "GRN"
                                Else
                                    vSql = "SELECT * FROM m14GRNDetItem " _
                                         & "WHERE StockID = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "stockid", i)) & "' " _
                                         & "AND GrNote = '" & GetDsValue(pRsDetail, "grnote", i) & "" & "' "
                                    vRsTemp = cls00Connection.getDataSet(vSql)

                                    With vRsTemp
                                        If RowCount(vRsTemp) > 0 Then
                                            For ii = 0 To RowCount(vRsTemp) - 1
                                                If StockItemCode_Exist(GetDsValue(pRsDetail, "stockid", i), GetDsValue(vRsTemp, "IDNO", ii), GetDsValue(vRsTemp, "code", ii)) = True Then
                                                    vSql = "UPDATE m14StockItem SET LastAddEditDate=GETDATE(), Status = 'I',OutSource='GINT',OutRef='" & GetDsValue(vRsTemp, "grnote", ii) & "',OutPrice='" & GetDsValue(pRsDetail, "UnitPr", i) & "',OutDate=CONVERT(DATETIME,'" & GetDsValue(pRsHeader, "GrDate") & "', 103), " _
                                                         & "LastAddEditStaff='" & cls00Regional.String_Filter(vpStaffId) & "', LastAddEditDate=GetDate() " _
                                                         & "WHERE StockID = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "stockid", i)) & "' " _
                                                         & "AND IDNo = '" & GetDsValue(vRsTemp, "IDNO", ii) & "" & "' " _
                                                         & "AND GrndetItemCode = '" & GetDsValue(vRsTemp, "code", ii) & "' "
                                                Else
                                                    vSql = "UPDATE m14StockItem SET LastAddEditDate=GETDATE(), Status = 'I',OutSource='GINT',OutRef='" & GetDsValue(vRsTemp, "grnote", ii) & "',OutPrice='" & GetDsValue(pRsDetail, "UnitPr", i) & "',OutDate=CONVERT(DATETIME,'" & GetDsValue(pRsHeader, "GrDate") & "', 103), " _
                                                         & "LastAddEditStaff='" & cls00Regional.String_Filter(vpStaffId) & "', LastAddEditDate=GetDate() " _
                                                         & ",GRNdetItemcode='" & GetDsValue(vRsTemp, "code", ii) & "'" _
                                                         & "WHERE StockID = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "stockid", i)) & "' " _
                                                         & "AND IDNo = '" & GetDsValue(vRsTemp, "IDNO", ii) & "" & "' " _
                                                         & "AND status = 'O' "
                                                End If
                                                cls00Connection.UpdateData(vSql)
                                            Next ii
                                        End If
                                    End With

                                    LStype = "GIN"
                                End If

                                vRsTemp = New DataSet
                                vRsTemp = cls00Connection.getDataSet("SELECT top 1 code FROM m14StockTrans WHERE DocRef = '" &
                                   cls00Regional.String_Filter(vDocRef) & "' ORDER BY code DESC ")
                                If RowCount(vRsTemp) > 0 Then LNtrid = Val(GetDsValue(vRsTemp, "code"))

                                vSql = "INSERT INTO m14StockItemTrans (TRID,StockID,LOCATION,STKLOCA," &
                                    "TRDATE,TRTYPE,CTYPE,CCODE,CNAME,QTYIN,UCOST,TCOST,TPRICE," &
                                    "REFER,DOCREF,IDNo,STAFFID) SELECT " & LNtrid & ",A.StockID,A.Location,A.StkLoca, " &
                                    "CONVERT(DATETIME,'" & GetDsValue(pRsHeader, "GrDate") & "', 103), " &
                                    "'" & LStype & "', " &
                                    "'" & GetDsValue(pRsHeader, "CType") & "', " &
                                    "'" & GetDsValue(pRsHeader, "CCode") & "', " &
                                    "'" & cls00Regional.String_Filter(GetDsValue(pRsHeader, "CName")) & "', " &
                                    "1,A.UnitPr,A.Value,0,A.GrNote" & ", " &
                                    "'" & vDocRef & "', B.IDNo, " &
                                    "'" & cls00Regional.String_Filter(GetDsValue(pRsHeader, "staffid")) & "' " &
                                    "FROM m14GRNdet A, m14GRNdetItem B WHERE " &
                                    "A.GrNote = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "grnote", i)) & "' AND " &
                                    "A.StockID = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "stockid", i)) & "' AND " &
                                    "A.GrNote = B.GrNote AND " &
                                    "A.StockID = B.StockID "
                                cls00Connection.UpdateData(vSql)
                            End If

                            Call cls14Stock.m14Stock_OnOrder_Recal(GetDsValue(pRsDetail, "StockID"))

                            dsCheckMoreThanOneDetail.Clear()
                            dsCheckMoreThanOneDetail.Dispose()
                        Else 'Reverse
                            If GetDsValue(pRsDetail, "PoNo", i) <> "" Then
                                'Recal On Order
                                Call m14Stock_OnOrder_Recal(GetDsValue(pRsDetail, "stockid", i))

                                'Recal PO -- Quantity IN
                                Call cls02Po.m02Po_QuantityIn_Recal(GetDsValue(pRsDetail, "PoNo", i), GetDsValue(pRsDetail, "stockid", i),
                                                           Val(GetDsValue(pRsDetail, "POCODE", i)))
                                Call cls02Po.m02PoMatrix_QuantityIn_Recal(GetDsValue(pRsDetail, "PoNo", i), Val(GetDsValue(pRsDetail, "MatrixCode", i)))
                            End If
                            If GetDsValue(pRsHeader, "Type") <> "RETN" Then
                                Call m14GRNUpdateForeignCurr(GetDsValue(pRsDetail, "stockid", i))
                            End If
                            If Val(GetDsValue(pRsDetail, "POCODE", i)) <> 0 Then
                                cls00Connection.UpdateData("update m02podet set GRNQuantityIn=isnull(GRNQuantityIn,0)-" & Val(GetDsValue(pRsDetail, "QtyIn", i)) & " where code=" & Val(GetDsValue(pRsDetail, "POCODE", i)))
                            End If
                            'Reduce OnHand and CostValue
                            Dim dsCheckMoreThanOneDetail As DataSet = cls00Connection.getDataSet("SELECT *,'REVERSE' AS pAction FROM m14GrnDet WHERE GRNOTE='" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "GRNOTE", i)) & "' " &
                                                                                                 "AND STOCKID='" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "stockid", i)) & "' ")

                            Call m14StockLocation_OnHand(GetDsValue(pRsDetail, "stockid", i), GetDsValue(pRsDetail, "Location", i), GetDsValue(pRsDetail, "stkloca", i),
                               -Val(GetDsValue(pRsDetail, "Value", i)) - Val(GetDsValue(pRsDetail, "AddVal", i)) - Val(GetDsValue(pRsDetail, "ManualAddValue", i)),
                               -Val(GetDsValue(pRsDetail, "QtyIN", i)), dsCheckMoreThanOneDetail, True, , , GetDsValue(pRsHeader, "GrDate"),
                               -Val(GetDsValue(pRsDetail, "Value", i)))

                            cls14StockTrans.m14Stock_DeleteTransaction(GetDsValue(pRsHeader, "grnote"), GetDsValue(pRsDetail, "stockid", i))

                            'Consignment
                            If GetDsValue(pRsHeader, "ConsignYN") = "Y" Then
                                Call m14StockLocation_OnHand(GetDsValue(pRsDetail, "stockid", i), GetDsValue(pRsHeader, "CCode") & "", "",
                                   Val(GetDsValue(pRsDetail, "Value", i)) + Val(GetDsValue(pRsDetail, "AddVal", i)) + Val(GetDsValue(pRsDetail, "ManualAddValue", i)), Val(GetDsValue(pRsDetail, "QtyIN", i)), New DataSet, False, , , GetDsValue(pRsHeader, "GrDate") & "",
                                   Val(GetDsValue(pRsDetail, "Value", i)))
                            End If

                            If m14GRNdet_UniqueID_Exist(GetDsValue(pRsDetail, "grnote", i), GetDsValue(pRsDetail, "stockid", i)) = True Then
                                If GetDsValue(pRsHeader, "Type") = "RECV" Then
                                    vSql = "DELETE FROM m14StockItem WHERE INREF = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "grnote", i)) & "' AND INSOURCE ='GRNT' "
                                    cls00Connection.UpdateData(vSql)
                                Else
                                    vSql = "SELECT * FROM m14GRNDetItem " _
                                         & "WHERE StockID = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "stockid", i)) & "' " _
                                         & "AND GrNote = '" & GetDsValue(pRsDetail, "grnote", i) & "' "
                                    vRsTemp = cls00Connection.getDataSet(vSql)

                                    With vRsTemp
                                        If RowCount(vRsTemp) > 0 Then
                                            For iii = 0 To RowCount(vRsTemp) - 1
                                                vSql = "UPDATE m14StockItem SET Status = 'O' " _
                                                     & " ,OutSource='' " _
                                                     & " ,OutRef='' " _
                                                     & " ,OutPrice=0 " _
                                                     & " ,OutDate=null " _
                                                     & " ,LastAddEditStaff='" & cls00Regional.String_Filter(vpStaffId) & "', LastAddEditDate=GetDate() " _
                                                     & " WHERE StockID = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "stockid", i)) & "' " _
                                                     & " AND IDNo = '" & GetDsValue(vRsTemp, "IDNO", iii) & "' and  GRNdetItemcode ='" & cls00Regional.String_Filter(GetDsValue(vRsTemp, "code", iii)) & "' "
                                                cls00Connection.UpdateData(vSql)
                                            Next iii
                                        End If
                                    End With
                                End If

                                vSql = "DELETE FROM m14StockItemTrans WHERE REFER = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "grnote", i)) & "' "
                                cls00Connection.UpdateData(vSql)
                            End If

                            Call m14Stock_OnOrder_Recal(GetDsValue(pRsDetail, "stockid", i))

                            dsCheckMoreThanOneDetail.Clear()
                            dsCheckMoreThanOneDetail.Dispose()


                            Using tempds = cls00Connection.getDataSet("Select Top 1 A.OUnitPr , B.* From m14GRNDet A inner Join  m14Grn B on A.GRNote = B.GRNote " &
                                                                      " Inner Join m07EventLog C on B.GRNOTe = C.DocRef where A.StockID = '" & GetDsValue(pRsDetail, "stockid", i) & "' " &
                                                                      " And B.STATUS = 'P' order by c.LogDate desc ")
                                If RowCount(tempds) > 0 Then


                                    vSql = "UPDATE m14Stock SET LSTVIINV = '" & GetDsValue(tempds, "grnote") & "', " &
                                 "LSTVIDT = CONVERT(DATETIME, '" & GetDsValue(tempds, "GrDate") & "',103), " &
                                 "LSTVICURR = '" & GetDsValue(tempds, "CURR") & "', " &
                                 "LSTVICST = " & Val(GetDsValue(tempds, "OUnitPr")) &
                                 " WHERE StockID = '" & cls00Regional.String_Filter(Trim$(GetDsValue(pRsDetail, "stockid", i))) & "'"
                                    cls00Connection.UpdateData(vSql)
                                Else


                                    vSql = "UPDATE m14Stock SET LSTVIINV = '', LSTVIDT = null, LSTVICURR = '',LSTVICST = 0 WHERE StockID = '" &
                                          cls00Regional.String_Filter(Trim$(GetDsValue(pRsDetail, "stockid", i))) & "'"
                                    cls00Connection.UpdateData(vSql)
                                End If
                            End Using
                        End If

                        Call cls14Stock.m14Stock_UpdateStockCostTrans("GRN", GetDsValue(pRsDetail, "grnote", i), GetDsValue(pRsHeader, "GrDate"), GetDsValue(pRsDetail, "stockid", i), avgCost, pAction)
                End Select
            End With
        Catch ex As Exception
            MsgBox("<z14Stock.m14Stock_UniqueID> " & ex.Message)
        End Try
    End Sub
    'finish

    Private Sub m14GRNUpdateForeignCurr(pStockID As String)
        Using dsTmp As DataSet = cls00Connection.getDataSet("
            SELECT TOP 1 A.Curr, B.OUnitPR FROM m14GRN A INNER JOIN m14GRNDet B ON A.GRNote=B.GRNote
            WHERE B.StockID='" & cls00Regional.String_Filter(pStockID) & "' AND A.Curr<>'" & cls00Regional.String_Filter(vppCurrBase) & "'
                AND A.Status='P' AND IsNull(A.Type, '')<>'RETN' ORDER BY A.GRDate DESC, A.CODE DESC")
            If RowCount(dsTmp) > 0 Then
                cls00Connection.UpdateData("UPDATE m14Stock SET LstForeignCurr='" & cls00Regional.String_Filter(GetDsValue(dsTmp, "Curr")) & "',LstForeignCost=" & Val(GetDsValue(dsTmp, "OUnitPR")) & " WHERE StockID='" & cls00Regional.String_Filter(pStockID) & "'")
            Else
                cls00Connection.UpdateData("UPDATE m14Stock SET LstForeignCurr='',LstForeignCost=0 WHERE StockID='" & cls00Regional.String_Filter(pStockID) & "'")
            End If
        End Using

    End Sub
    'Insert records for Stock under SubCode PROJ, ItemSubCode STCK
    Public Sub m14StckProjOnHand(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String,
        ByVal pProjectCode As String, ByVal pQty As Double)
        Try
            Dim LSsql As String, LSsql1 As String = "", LRsTemp As New DataSet
            LSsql = "SELECT * FROM m14StckProjOnHand WHERE StockID = '" & cls00Regional.String_Filter(pStockID & "") & "' " _
                  & "AND Location = '" & cls00Regional.String_Filter(pLocation & "") & "' " _
                  & "AND StkLoca = '" & cls00Regional.String_Filter(pStkLoca & "") & "' " _
                  & "AND ProjectCode = '" & cls00Regional.String_Filter(pProjectCode & "") & "' "
            LRsTemp = cls00Connection.getDataSet(LSsql)

            If RowCount(LRsTemp) <= 0 Then
                LSsql = "INSERT INTO m14StckProjOnHand(StockID, Location, StkLoca, ProjectCode, OnHand) VALUES('" _
                      & cls00Regional.String_Filter(pStockID) & "', '" & cls00Regional.String_Filter(pLocation) & "', '" _
                      & cls00Regional.String_Filter(pStkLoca) & "', '" & cls00Regional.String_Filter(pProjectCode) & "', " & pQty & ") "
                cls00Connection.UpdateData(LSsql)
            Else
                LSsql = "UPDATE m14StckProjOnHand SET OnHand = 0 " _
                      & "WHERE OnHand Is NULL " _
                      & "AND StockID = '" & cls00Regional.String_Filter(pStockID) & "' " _
                      & "AND StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' " _
                      & "AND Location = '" & cls00Regional.String_Filter(pLocation) & "' " _
                      & "AND ProjectCode = '" & cls00Regional.String_Filter(pProjectCode) & "' "
                cls00Connection.UpdateData(LSsql)

                LSsql = "UPDATE m14StckProjOnHand SET OnHand = OnHand + " & pQty & " " _
                      & "WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' " _
                      & "AND StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' " _
                      & "AND Location = '" & cls00Regional.String_Filter(pLocation) & "' " _
                      & "AND ProjectCode = '" & cls00Regional.String_Filter(pProjectCode) & "' "
                cls00Connection.UpdateData(LSsql)
            End If

        Catch ex As Exception
            MsgBox("<z14Stock.m14StckProjOnHand> " & ex.Message)
        End Try
    End Sub
    'finish
    'Parameters: Stock ID, Wh/Branch, Stk Loca, Total Cost Value, Quantity, Stock Unique ID  '            Stock Current Location, Date for new Stk Loca,  Cost Value without Additional Cost Markup
    Public Sub m14StockLocation_OnHand(ByVal pStockID As String,
                                    ByVal pLocation As String,
                                    ByVal pStkLoca As String,
                                    ByVal pCostValue As Double,
                                    ByVal pQty As Double,
                                    ByVal pGRNDet As DataSet,
                                    ByVal pIsUpdateFromGRN As Boolean,
                                    Optional ByVal pIDNo As String = "",
                                    Optional ByVal pCurrLocation As String = "",
                                    Optional ByVal pDate As String = "",
                                    Optional ByVal pCostValue_NoACM As Double = 0,
                                    Optional ByVal pModules As String = "")
        Try
            Dim vSql As String, vSql1 As String = ""
            Dim vRsTemp As New DataSet


            Dim checkstkUpdate As DataSet = cls00Connection.getDataSet("Select 1 From m14Stock where StkUpdate = 'N' and stockID = '" & cls00Regional.String_Filter(pStockID) & "'")
            If RowCount(checkstkUpdate) > 0 Then Exit Sub

            If pCostValue_NoACM = 0 Then pCostValue_NoACM = pCostValue

            'Move the machine to the JOB SITE / RETURN
            vSql = "SELECT UniqueID from m14Stock WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "'"
            vRsTemp = cls00Connection.getDataSet(vSql)
            If RowCount(vRsTemp) > 0 Then
                If GetDsValue(vRsTemp, "UniqueID") = "Y" Then
                    cls00Connection.UpdateData("UPDATE m14StockItem SET CurrLocation = '" & cls00Regional.String_Filter(pCurrLocation) & "', " &
                                               "LastAddEditStaff='" & cls00Regional.String_Filter(vpStaffId) & "', LastAddEditDate=GetDate() " &
                                               "WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND IDNo = '" & cls00Regional.String_Filter(pIDNo) & "' ")
                    If pQty = 0 Then Exit Sub
                End If
            End If

            'Modify the onhand qty
            vSql = "Select DateA from m14StockOnHand Where " &
                    "StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                    "Location = '" & cls00Regional.String_Filter(pLocation) & "' AND " &
                    "StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' "
            vRsTemp = cls00Connection.getDataSet(vSql)

            If RowCount(vRsTemp) <= 0 Then
                ' Get Stocks Default Init Date from Parameter not from System Date anymore
                Dim LSdateDiff As Object    'Add in Init Information, 29/08/2006
                Dim LStimeDiff As String

                If Not IsDate(vppZStockDefInit) Then
                    If Not IsDate(pDate) Then pDate = Now
                    LSdateDiff = DateAdd(DateInterval.Day, -1, CDate(pDate))

                    vSql = "INSERT INTO m14StockOnhand (Location, StkLoca, StockID, OnHand, CostValue," &
                         "DateA, QtyDiff, StaffDiff, TimeDiff, DateDiff, EntryStaff, EntryDate, LastAddEditStaff, LastAddEditDate) " &
                         "Values ('" & cls00Regional.String_Filter(pLocation) & "', '" & cls00Regional.String_Filter(pStkLoca) & "','" &
                         cls00Regional.String_Filter(pStockID) & "', 0," & pCostValue & "," &
                         "CONVERT(DATETIME,'" & pDate & "', 103)," &
                         "0,'SYSTEM','" & Format(Now, "hh:mm:ss") & "'," &
                         "CONVERT(DATETIME,'" & LSdateDiff & "',103),'" & cls00Regional.String_Filter(Strings.Left(vpStaffId, 25)) & "'," &
                         "getDate(),'" & cls00Regional.String_Filter(Strings.Left(vpStaffId, 25)) & "',getDate()) "
                Else
                    LSdateDiff = "CONVERT(DATETIME, '" & vppZStockDefInit & "', 103) "
                    LStimeDiff = "00:00:00"

                    vSql = "INSERT INTO m14StockOnhand (Location, StkLoca, StockID, OnHand, CostValue," _
                         & "DateA, QtyDiff, StaffDiff, TimeDiff, DateDiff, EntryStaff, EntryDate, LastAddEditStaff, LastAddEditDate) " _
                         & "Values ('" & cls00Regional.String_Filter(pLocation) & "', '" & cls00Regional.String_Filter(pStkLoca) & "','" _
                         & cls00Regional.String_Filter(pStockID) & "', 0," & pCostValue & "," _
                         & "CONVERT(DATETIME,'" & pDate & "', 103)," _
                         & "0,'SYSTEM','" & LStimeDiff & "'," & LSdateDiff & ",'" & cls00Regional.String_Filter(Strings.Left(vpStaffId, 25)) & "'," &
                         "getDate(),'" & cls00Regional.String_Filter(Strings.Left(vpStaffId, 25)) & "',getDate()) "
                End If

                cls00Connection.UpdateData(vSql)
            Else
                If IsDate(GetDsValue(vRsTemp, "DateA")) Then
                    pDate = GetDsValue(vRsTemp, "DateA")
                Else
                    pDate = Now
                End If

                vSql = " UPDATE m14StockOnHand Set isActivate = 1, OnHand = CASE WHEN OnHand Is Null THEN 0 ELSE OnHand END, DateA = CONVERT(DateTime,'" & pDate & "',103), " &
                       " LastAddEditStaff = '" & cls00Regional.String_Filter(Strings.Left(vpStaffId, 25)) & "', " &
                       " LastAddEditDate = getDate() " &
                       " WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                       " StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' AND " &
                       " Location = '" & cls00Regional.String_Filter(pLocation) & "'"

                cls00Connection.UpdateData(vSql)
            End If

            If vppCompanyName Like "*JAE AUTO PTE LTD*" Then
                If vSql1 <> "" Then cls00Connection.UpdateData("INSERT INTO m01Notes(EntryDate,Notes) VALUES ('" & Now.ToString("yyyy-MM-dd HH:mm:ss") & "','" & cls00Regional.String_Filter(vSql1) & "') ")
                cls00Connection.UpdateData("INSERT INTO m01Notes(EntryDate,Notes) VALUES ('" & Now.ToString("yyyy-MM-dd HH:mm:ss") & "','" & cls00Regional.String_Filter(vSql) & "') ")
            End If

            vRsTemp.Clear()
            vRsTemp.Dispose()

            cls00Connection.UpdateData("UPDATE m14Stock Set BeforeGRQty=OnHand ,LastAddEditStaff='" & cls00Regional.String_Filter(Strings.Left(vpStaffId, 25)) & "', LastAddEdit=getDate() where StockID='" & cls00Regional.String_Filter(pStockID) & "'")

            ' Add "IF" stt to check for the module where GTN should not be updating anything in m14Stock table. Original source code in the IF stt does not amended.
            If UCase(pModules) <> "GTN" AndAlso UCase(pModules) <> "ADJT" Then
                'Stock CostValue
                If pQty <> 0 Then
                    ' for onhand < 0 and CostValue=0, will set current document cost to cost value
                    vSql = "UPDATE m14Stock Set CostValue=CASE WHEN CostValue=0 THEN OnHand * " & (pCostValue / pQty) & " ELSE CostValue END, 
                            CostValue_NoACM = CASE WHEN CostValue_NoACM=0 THEN OnHand * " & (pCostValue / pQty) & " ELSE CostValue_NoACM END
                            WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND OnHand < 0 "
                    cls00Connection.UpdateData(vSql)
                End If
                vSql = "UPDATE m14Stock Set CostValue=IsNull(CostValue, 0), CostValue_NoACM=IsNull(CostValue_NoACM, 0), OnHand=IsNull(OnHand, 0), AvgCost=IsNull(AvgCost, 0) 
                        WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' "
                cls00Connection.UpdateData(vSql)

                If vppManualCostDoesNotAffectAvgCost And cls00Common.pGetFiledValue("m14Stock", "ManualSlsCost", "StockID", pStockID, vpConnStr) = "Y" Then
                    vSql = "UPDATE m14Stock Set CostValue = CostValue + " & pCostValue &
                        " WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' "
                    cls00Connection.UpdateData(vSql)
                Else
                    If pIsUpdateFromGRN = True Then
                        If RowCount(pGRNDet) > 1 Then
                            Dim CostValue As Decimal = 0
                            Dim Quantity As Decimal = 0
                            Dim dsCheckAlreadyReverseUpdate As DataSet = cls00Connection.getDataSet("SELECT Code FROM m14GRNDet WHERE GRNOTE='" & cls00Regional.String_Filter(GetDsValue(pGRNDet, "GRNOTE")) & "' " &
                                                                                                    "And STOCKID='" & cls00Regional.String_Filter(GetDsValue(pGRNDet, "STOCKID")) & "' AND IsNull(AlreadyReverseUpdate,0)=0 ")
                            If RowCount(dsCheckAlreadyReverseUpdate) > 0 Then
                                For i = 0 To RowCount(pGRNDet) - 1
                                    If GetDsValue(pGRNDet, "pAction", i) = "REVERSE" Then
                                        CostValue = CostValue + (-Val(GetDsValue(pGRNDet, "Value", i)) - Val(GetDsValue(pGRNDet, "AddVal", i)) - Val(GetDsValue(pGRNDet, "ManualAddValue", i)))
                                        Quantity = Quantity + -Val(GetDsValue(pGRNDet, "QtyIN", i))
                                    Else
                                        CostValue = CostValue + (Val(GetDsValue(pGRNDet, "Value", i)) + Val(GetDsValue(pGRNDet, "AddVal", i)) + Val(GetDsValue(pGRNDet, "ManualAddValue", i)))
                                        Quantity = Quantity + Val(GetDsValue(pGRNDet, "QtyIN", i))
                                    End If
                                Next

                                vSql = "UPDATE m14Stock Set CostValue = CASE WHEN (OnHand+" & Quantity & ") = 0 Then 0 Else CostValue END + " & CostValue & " , 
                                        AvgCost = CASE WHEN (OnHand+" & Quantity & ") = 0 Then 0 Else (CostValue+" & CostValue & ") / (OnHand+" & Quantity & ") END " & "
                                        WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' "
                                cls00Connection.UpdateData(vSql)

                                For i = 0 To RowCount(dsCheckAlreadyReverseUpdate) - 1
                                    cls00Connection.UpdateData("UPDATE m14GRNDet SET AlreadyReverseUpdate=1 WHERE Code=" & Format2Value(GetDsValue(dsCheckAlreadyReverseUpdate, "Code", i)) & "")
                                Next
                            End If
                            dsCheckAlreadyReverseUpdate.Clear()
                            dsCheckAlreadyReverseUpdate.Dispose()
                        Else
                            If vpUpdateSalesFromModule_CHH = "CHH" Then
                                vSql = "UPDATE m14Stock Set CostValue = CASE WHEN OnHand=0 THEN 0 ELSE CostValue END + " & pCostValue & ", 
                                        AvgCost = CASE WHEN (OnHand+" & pQty & ") = 0 Then AvgCost ELSE (CASE WHEN OnHand=0 THEN 0 ELSE CostValue END+" & pCostValue & ") / (OnHand+" & pQty & ") END " & " 
                                        WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' "

                            Else
                                vSql = "UPDATE m14Stock Set CostValue = CASE WHEN (OnHand+" & pQty & ") = 0 Then 0 Else CostValue END+" & pCostValue & " , 
                                        AvgCost = CASE WHEN (OnHand+" & pQty & ") = 0 Then 0 Else (CostValue+" & pCostValue & ") / (OnHand+" & pQty & ") END " & "
                                        WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' "

                            End If
                            cls00Connection.UpdateData(vSql)
                        End If
                    Else
                        If vpUpdateSalesFromModule_CHH = "CHH" Then
                            Dim tempDs As DataSet = cls00Connection.getDataSet("Select OnHand From m14Stock Where StockID='" & cls00Regional.String_Filter(pStockID) & "' ")
                            If (Format2Value(GetDsValue(tempDs, "OnHand")) + pQty) <> 0 Then
                                vSql = "UPDATE m14Stock Set CostValue = CASE WHEN OnHand=0 THEN 0 ELSE CostValue END + " & pCostValue & ", 
                                        AvgCost = CASE WHEN (OnHand+" & pQty & ") = 0 Then 0 ELSE (CASE WHEN OnHand=0 THEN 0 ELSE CostValue END+" & pCostValue & ") / (OnHand+" & pQty & ") END " & " 
                                        WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' "
                                cls00Connection.UpdateData(vSql)
                            End If
                        Else
                            vSql = "UPDATE m14Stock Set CostValue = CASE WHEN (OnHand+" & pQty & ") = 0 Then 0 Else CostValue END+" & pCostValue & ", 
                                    AvgCost = CASE WHEN (OnHand+" & pQty & ") = 0 Then 0 Else (CostValue+" & pCostValue & ") / (OnHand+" & pQty & ") END " & "
                                    WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' "
                            cls00Connection.UpdateData(vSql)
                        End If
                    End If
                End If

                vSql = "UPDATE m14Stock Set CostValue_NoACM = CostValue_NoACM + " & pCostValue_NoACM & " WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' "
                cls00Connection.UpdateData(vSql)

                'Stock OnHand
                If vppIsSkipOnhandRecalculate Then
                    cls00Connection.UpdateData("UPDATE m14StockOnhand SET IsActivate=1, Onhand=Onhand+" & pQty & " WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND 
                                                Location = '" & cls00Regional.String_Filter(pLocation) & "' AND 
                                                StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "'")
                    Call m14Stock_Onhand(pStockID)
                Else
                    Call m14StockOnhand_Onhand_Recal(pStockID, pLocation, pStkLoca)
                End If
                Call m14Stock_ReEncryptStockOnhand(pStockID)

                'Stock AvgCost
                vSql = "UPDATE m14Stock Set AvgCost = CostValue/OnHand, AvgCost_NoACM = CostValue_NoACM / OnHand WHERE OnHand <> 0 And StockID = '" & cls00Regional.String_Filter(pStockID) & "' "
                cls00Connection.UpdateData(vSql)
            Else
                'Stock OnHand
                Call m14StockOnhand_Onhand_Recal(pStockID, pLocation, pStkLoca)
                Call m14Stock_ReEncryptStockOnhand(pStockID)
            End If

        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    'finish

    Public Sub m14StockOnhand_RecalAll()
        Try
            Call cls07Maintain.EventLog_Insert("SYSTEM", "STOCK", "ONHAND-RECALCULATE", "START", Now, 0, 0, 0, "", "Recalculate all stock onhand start", 0)
            Using dsOnhand As DataSet = cls00Connection.getDataSet("SELECT DISTINCT StockID, Location, StkLoca FROM m14StockOnhand WHERE IsActivate=1")
                For Each r As DataRow In dsOnhand.Tables(0).Rows
                    Call m14StockOnhand_Onhand_Recal(r("StockID").ToString(), r("Location").ToString(), r("StkLoca").ToString())
                Next
            End Using
            Call cls07Maintain.EventLog_Insert("SYSTEM", "STOCK", "ONHAND-RECALCULATE", "COMPLETE", Now, 0, 0, 0, "", "Recalculate all stock onhand completed", 0)
        Catch ex As Exception
            Call cls07Maintain.EventLog_Insert("SYSTEM", "STOCK", "ONHAND-RECALCULATE", "FAIL", Now, 0, 0, 0, "", Strings.Left(ex.StackTrace, 2000), 0)
        End Try
    End Sub

    Public Sub m14Stock_UpdateStockCostTrans(ByVal pModuleX As String, ByVal pRefDocNo As String, ByVal pDocDate As String, ByVal pStockID As String,
                                             ByVal pAvgCostOld As Decimal, ByVal pAction As String)

        Dim sqlCode As Integer = cls00Common.InitSqlCode("m14StockCostTrans", "StockID", "StaffId", vpStaffId, vpConnStr)

        If DBSetNull2Zero("m14StockCostTrans", "CODE", sqlCode) = False Then Throw New Exception("SET NUMBERIC ERROR !")

        Dim strSql As String = "UPDATE m14StockCostTrans set " &
                                    " DocDate=@DocDate, " &
                                    " ModuleX=@ModuleX ," &
                                    " RefDocNo=@RefDocNo ," &
                                    " StockID=@StockID ," &
                                    " AvgCostOld=@AvgCostOld, " &
                                    " AvgCostNew=@AvgCostNew , " &
                                    " ActionType=@ActionType , " &
                                    " StaffID=@StaffID, " &
                                    " TrDate=GetDate() " &
                                    " WHERE CODE =@CODE "

        Try
            ' Establish Connection
            Dim conn As New SqlConnection(vpConnStr)
            conn.Open()

            Dim dsFieldLength As New DataSet
            dsFieldLength = pGetTableFields("m14StockCostTrans", vpConnStr)

            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            ' Add Command Parameters 
            cmdSql.Parameters.Add(New SqlParameter("@DocDate", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@ModuleX", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@RefDocNo", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@StockID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@AvgCostOld", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@AvgCostNew", SqlDbType.Decimal))

            If pAction = "U" Then
                pAction = "UPDATE"
            ElseIf pAction = "R" Then
                pAction = "REVERSE"
            End If

            cmdSql.Parameters.Add(New SqlParameter("@ActionType", SqlDbType.NVarChar)).Value = Strings.Left(pAction, pGetFieldLength(dsFieldLength, "ActionType"))
                cmdSql.Parameters.Add(New SqlParameter("@StaffID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@CODE", SqlDbType.Decimal))

            ' Set Parameter Values
            If IsDate(pDocDate) Then
                cmdSql.Parameters("@DocDate").Value = CDate(pDocDate)
            Else
                cmdSql.Parameters("@DocDate").Value = DBNull.Value
            End If
            cmdSql.Parameters("@ModuleX").Value = Strings.Left(pModuleX, pGetFieldLength(dsFieldLength, "ModuleX"))
            cmdSql.Parameters("@RefDocNo").Value = Strings.Left(pRefDocNo, pGetFieldLength(dsFieldLength, "RefDocNo"))
            cmdSql.Parameters("@StockID").Value = Strings.Left(pStockID, pGetFieldLength(dsFieldLength, "StockID"))
            cmdSql.Parameters("@AvgCostOld").Value = Val(pAvgCostOld)
            cmdSql.Parameters("@AvgCostNew").Value = Val(m14Stock_AvgCostForSales(pStockID, pDocDate))
            cmdSql.Parameters("@StaffID").Value = Strings.Left(vpStaffId, pGetFieldLength(dsFieldLength, "StaffID"))

            cmdSql.Parameters("@CODE").Value = sqlCode

            ' Execute Query
            cmdSql.ExecuteNonQuery()
            Call cls00Common.pProcessNullFields("m14StockCostTrans", vpConnStr, "CODE=" & sqlCode)

            ' Close Connection 
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Function m14Stock_AvgCost_NoACM(ByVal pStockID As String) As Double
        Try
            Dim vRsTemp As New DataSet
            vRsTemp = cls00Connection.getDataSet("SELECT AvgCost_NoACM FROM m14Stock WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "'")
            If RowCount(vRsTemp) <= 0 Then
                m14Stock_AvgCost_NoACM = 0
            Else
                m14Stock_AvgCost_NoACM = Val(GetDsValue(vRsTemp, "AVGCOST_NOACM"))
            End If
            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            m14Stock_AvgCost_NoACM = 0
            Throw ex
        End Try
    End Function
    'finish
    Public Function m14GRNdet_UniqueID_Exist(ByVal pGrNote As String, ByVal pStockID As String, Optional ByVal pDocType As String = "", Optional ByVal pCode As Integer = 0) As Boolean
        Try
            Dim vRsTemp As New DataSet
            Dim strQuery As String = ""
            strQuery = "SELECT * FROM m14GRNdetItem WHERE " &
                    "GrNote = '" & cls00Regional.String_Filter(pGrNote) & "' AND " &
                    "StockID = '" & cls00Regional.String_Filter(pStockID) & "' "

            If Trim(pDocType) <> "" Then
                strQuery += " and DocType='" & pDocType & "' "
            End If

            If pCode <> 0 Then
                strQuery += " and RefDetCode=" & pCode & " "
            End If

            vRsTemp = cls00Connection.getDataSet(strQuery)
            If RowCount(vRsTemp) <= 0 Then
                m14GRNdet_UniqueID_Exist = False
            Else
                m14GRNdet_UniqueID_Exist = True
            End If
            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            m14GRNdet_UniqueID_Exist = False
            MsgBox("<z14Stock.m14GRNdet_UniqueID_Exist> " & ex.Message)
        End Try
    End Function

    Public Function m14Package_PackageID_Exist(ByVal pPackageID As String) As Boolean
        Try
            Dim vRsTemp As New DataSet
            vRsTemp = cls00Connection.getDataSet("SELECT * FROM m14Package WHERE " &
                    "PackageID = '" & cls00Regional.String_Filter(pPackageID) & "'")
            If RowCount(vRsTemp) <= 0 Then
                m14Package_PackageID_Exist = False
            Else
                m14Package_PackageID_Exist = True
            End If
            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            m14Package_PackageID_Exist = False
            MsgBox("<z14Stock.m14Package_PackageID_Exist> " & ex.Message)
        End Try
    End Function

    'finish
    Private Function StockItemCode_Exist(ByVal stockid As String, ByVal IDNO As String, ByVal code As String) As Boolean '[chengwenkai]st1003-17 1208 150310
        Try
            Dim CodeExist As New DataSet
            CodeExist = cls00Connection.getDataSet("select * from m14stockitem where stockID='" & cls00Regional.String_Filter(stockid & "") & "' and idno='" & cls00Regional.String_Filter(IDNO & "") & "' and grndetitemcode=" & cls00Regional.String_Filter(code & "") & " ")
            If RowCount(CodeExist) > 0 Then
                StockItemCode_Exist = True
            Else
                StockItemCode_Exist = False
            End If
            CodeExist.Clear()
            CodeExist.Dispose()
        Catch ex As Exception
            StockItemCode_Exist = False
            MsgBox("<z14Stock.StockItemCode_Exist> " & ex.Message)
        End Try
    End Function

    Public Sub Update_GTN(ByVal pRsHeader As DataSet, ByVal pRsDetail As DataSet, ByVal i As Integer, ByVal pAction As String, Optional pPrompt As Boolean = True)
        Try
            Dim vSql As String
            Dim LNtrid As Double
            Dim vRsTemp As New DataSet

            With pRsDetail
                If pAction = "U" Then
                    'Add OnHand and CostValue
                    Dim stkAvgCost As Decimal = m14Stock_AvgCost(GetDsValue(pRsDetail, "StockID", i))
                    Call m14StockLocation_OnHand(GetDsValue(pRsDetail, "StockID", i), GetDsValue(pRsDetail, "Location", i), GetDsValue(pRsDetail, "StkLoca", i),
                        -Val(GetDsValue(pRsDetail, "Qty", i)) * m14Stock_AvgCost(GetDsValue(pRsDetail, "StockID", i)), -Val(GetDsValue(pRsDetail, "Qty", i)), New DataSet, False, , , GetDsValue(pRsHeader, "GTDATE"), , "GTN")
                    Call m14StockLocation_OnHand(GetDsValue(pRsDetail, "StockID", i), GetDsValue(pRsDetail, "Location2", i), GetDsValue(pRsDetail, "StkLoca2", i),
                        Val(GetDsValue(pRsDetail, "Qty", i)) * m14Stock_AvgCost(GetDsValue(pRsDetail, "StockID", i)), Val(GetDsValue(pRsDetail, "Qty", i)), New DataSet, False, , , GetDsValue(pRsHeader, "GTDATE"), , "GTN")

                    Dim vDocRef As String
                    vDocRef = cls00DocControl.DocControl_Add("STRN", 4, Format(Now, "yyyyMM"))

                    Dim tCost As Decimal = Val(GetDsValue(pRsDetail, "Qty", i)) * stkAvgCost
                    'Insert Transaction
                    Call cls14StockTrans.m14Stock_AddStockTransaction(GetDsValue(pRsDetail, "StockID", i), GetDsValue(pRsDetail, "Location", i), GetDsValue(pRsDetail, "StkLoca", i),
                                                      "", GetDsValue(pRsHeader, "GTDATE"), "GTOT", "", "", "", "",
                                                      Val(GetDsValue(pRsDetail, "Qty", i)), 0, stkAvgCost, tCost, 0, 0, 0, GetDsValue(pRsDetail, "GTNote", i), vDocRef,
                                                      Val(m14Stock_Onhand(GetDsValue(pRsDetail, "stockid", i))), Val(m14Stock_AvgCost(GetDsValue(pRsDetail, "stockid", i))),
                                                      Val(m14Stock_AvgCost_NoACM(GetDsValue(pRsDetail, "stockid", i))), "", GetDsValue(pRsHeader, "StaffCode"))

                    Call cls14StockTrans.m14Stock_AddStockTransaction(GetDsValue(pRsDetail, "StockID", i), GetDsValue(pRsDetail, "Location2", i), GetDsValue(pRsDetail, "StkLoca2", i),
                                                      "", GetDsValue(pRsHeader, "GTDATE"), "GTIN", "", "", "", "", 0, Val(GetDsValue(pRsDetail, "Qty", i)), stkAvgCost, tCost,
                                                      0, 0, 0, GetDsValue(pRsDetail, "GTNote", i), vDocRef, Val(m14Stock_Onhand(GetDsValue(pRsDetail, "stockid", i))),
                                                      Val(m14Stock_AvgCost(GetDsValue(pRsDetail, "stockid", i))), Val(m14Stock_AvgCost_NoACM(GetDsValue(pRsDetail, "stockid", i))),
                                                      "", GetDsValue(pRsHeader, "StaffCode"))

                    If m14GRNdet_UniqueID_Exist(GetDsValue(pRsDetail, "GTNote", i) & "", GetDsValue(pRsDetail, "StockID", i)) = True Then
                        vRsTemp = New DataSet
                        vSql = "SELECT * FROM m14GTNDet A, m14GRNDetItem B WHERE A.GtNote = '" & GetDsValue(pRsDetail, "GTNote", i) & "' " _
                             & "AND A.StockID = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "StockID", i)) & "' AND A.GtNote = B.GrNote " _
                             & "AND A.StockID = B.StockID "
                        vRsTemp = cls00Connection.getDataSet(vSql)

                        If Not RowCount(vRsTemp) Then
                            For j = 0 To RowCount(vRsTemp) - 1
                                vSql = "UPDATE m14StockItem SET LastAddEditDate=GETDATE(), Location = '" & GetDsValue(vRsTemp, "Location2", j) & "', " _
                                                                     & "StkLoca = '" & GetDsValue(vRsTemp, "StkLoca2", j) & "' " _
                                                                     & "WHERE IDNo = '" & GetDsValue(vRsTemp, "IDNO", j) & "' " _
                                                                     & "AND StockID = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "StockID", i)) & "' "
                                cls00Connection.UpdateData(vSql)
                            Next j
                        End If

                        vRsTemp = cls00Connection.getDataSet("SELECT top 1 code FROM m14StockTrans WHERE DocRef = '" &
                            cls00Regional.String_Filter(vDocRef) & "' ORDER BY code DESC ")

                        If RowCount(vRsTemp) > 0 Then LNtrid = Val(GetDsValue(vRsTemp, "Code"))

                        vSql = "INSERT INTO m14StockItemTrans (TRID,StockID,LOCATION,STKLOCA," &
                            "TRDATE,TRTYPE,CTYPE,CCODE,CNAME,QTYIN,UCOST,TCOST,TPRICE," &
                            "REFER,DOCREF,IDNo,STAFFID) SELECT " & LNtrid & ",A.StockID,A.Location,A.StkLoca, " &
                            "CONVERT(DATETIME,'" & GetDsValue(pRsHeader, "GTDATE") & "', 103), " &
                            "'GTIN', " &
                            "'', " &
                            "'', " &
                            "'', " &
                            "1,0,0,0,A.GtNote" & ", " &
                            "'" & vDocRef & "', B.IDNo, " &
                            "'" & cls00Regional.String_Filter(GetDsValue(pRsHeader, "StaffID")) & "' " &
                            "FROM m14GTNdet A, m14GRNdetItem B WHERE " &
                            "A.GtNote = '" & cls00Regional.String_Filter(GetDsValue(pRsHeader, "GTNote")) & "' AND " &
                            "A.StockID = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "StockID")) & "' AND " &
                            "A.GtNote = B.GrNote AND " &
                            "A.StockID = B.StockID "
                        cls00Connection.UpdateData(vSql)
                    End If
                Else
                    'Reduce OnHand and CostValue
                    'Call m14StockLocation_OnHand(!stockID & "", !Location & "", !StkLoca & "", _
                    '0, Val(!Qty & ""), , , pRsHeader!GTDATE & "")
                    'Call m14StockLocation_OnHand(!stockID & "", !Location2 & "", !StkLoca2 & "", _
                    '0, -Val(!Qty & ""), , , pRsHeader!GTDATE & "")
                    Call m14StockLocation_OnHand(GetDsValue(pRsDetail, "StockID", i) & "", GetDsValue(pRsDetail, "Location", i), GetDsValue(pRsDetail, "StkLoca", i),
                        Val(GetDsValue(pRsDetail, "Qty", i)) * m14Stock_AvgCost(GetDsValue(pRsDetail, "StockID", i)), Val(GetDsValue(pRsDetail, "Qty", i)), New DataSet, False, , ,
                        GetDsValue(pRsHeader, "GTDate"), , "GTN")
                    Call m14StockLocation_OnHand(GetDsValue(pRsDetail, "StockID", i), GetDsValue(pRsDetail, "Location2", i), GetDsValue(pRsDetail, "StkLoca2", i),
                        -Val(GetDsValue(pRsDetail, "Qty", i)) * m14Stock_AvgCost(GetDsValue(pRsDetail, "StockID", i)), -Val(GetDsValue(pRsDetail, "Qty", i)), New DataSet, False, , ,
                         GetDsValue(pRsHeader, "GTDate"), , "GTN")


                    cls14StockTrans.m14Stock_DeleteTransaction(GetDsValue(pRsDetail, "GTNote", i), GetDsValue(pRsDetail, "StockID", i))

                    'vSql = "DELETE FROM m14StockTrans Where REFER = '" & GetDsValue(pRsDetail, "GTNote", i) & "'"
                    'cls00Connection.UpdateData(vSql)

                    If m14GRNdet_UniqueID_Exist(GetDsValue(pRsDetail, "GTNote", i), GetDsValue(pRsDetail, "StockID", i)) = True Then
                        vRsTemp = New DataSet
                        vSql = "SELECT * FROM m14GTNDet A, m14GRNDetItem B WHERE A.GtNote = '" & GetDsValue(pRsDetail, "GTNote", i) & "' " _
                             & "AND A.StockID = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "StockID", i)) & "' AND A.GtNote = B.GrNote " _
                             & "AND A.StockID = B.StockID "
                        vRsTemp = cls00Connection.getDataSet(vSql)

                        If RowCount(vRsTemp) > 0 Then
                            For k = 0 To RowCount(vRsTemp) - 1
                                vSql = "UPDATE m14StockItem SET Location = '" & GetDsValue(vRsTemp, "Location", k) & "', " _
                                                                    & "StkLoca = '" & GetDsValue(vRsTemp, "StkLoca", k) & "' " _
                                                                    & "WHERE IDNo = '" & GetDsValue(vRsTemp, "IDNO", k) & "' " _
                                                                    & "AND StockID = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "StockID", i)) & "' "
                                cls00Connection.UpdateData(vSql)
                            Next k
                        End If

                        vSql = "DELETE FROM m14StockItemTrans WHERE REFER = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "GTNote", i)) & "' "
                        cls00Connection.UpdateData(vSql)
                    End If
                End If
            End With
        Catch ex As Exception
            If pPrompt = True Then MsgBox("<z14Stock.Update_GTN> " & ex.Message)
        End Try
    End Sub
    'finish
    Public Function m14Stock_StkGroup(ByVal pStockID As String) As String
        Try
            Dim vRsTemp As New DataSet
            vRsTemp = cls00Connection.getDataSet("SELECT StkGroup FROM M14STOCK WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "'")
            If RowCount(vRsTemp) <= 0 Then
                m14Stock_StkGroup = ""
            Else
                m14Stock_StkGroup = GetDsValue(vRsTemp, "StkGroup")
            End If
            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            m14Stock_StkGroup = ""
            MsgBox("<z14Stock.m14Stock_StkGroup> " & ex.Message)
        End Try
    End Function
    'finish
    Public Function m14Stock_BarCode_Exist(ByVal pBarCode As String) As Boolean
        Try
            Dim ds As New DataSet
            ds = cls00Connection.getDataSet("SELECT * FROM M14Stock WHERE BarCode = '" & cls00Regional.String_Filter(pBarCode) & "'")
            If RowCount(ds) <= 0 Then
                m14Stock_BarCode_Exist = False
            Else
                m14Stock_BarCode_Exist = True
            End If
            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            m14Stock_BarCode_Exist = False
            MsgBox("<z14Stock.m14Stock_BarCode_Exist> " & ex.Message)
        End Try
    End Function
    'finish
    Public Function m14Stock_BarCode_Count(ByVal pBarCode As String) As Integer
        Try
            Dim ds As New DataSet
            ds = cls00Connection.getDataSet("SELECT count(BarCode) as c FROM M14Stock WHERE BarCode = '" &
                cls00Regional.String_Filter(pBarCode) & "'")

            If RowCount(ds) <= 0 Then
                m14Stock_BarCode_Count = 0
            Else
                m14Stock_BarCode_Count = Val(GetDsValue(ds, "c"))
            End If
            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            m14Stock_BarCode_Count = 0
            MsgBox("<z14Stock.m14Stock_BarCode_Exist> " & ex.Message)
        End Try
    End Function
    'finish
    Public Function m14PackListDet_OriValue_Sum(ByVal pPackNo As String) As Double
        Try
            Dim vRs14PackListDet As New DataSet
            vRs14PackListDet = cls00Connection.getDataSet("SELECT SUM(OriValue) as A FROM m14PackListDet WHERE PackNo = '" & cls00Regional.String_Filter(pPackNo) & "' ")
            If RowCount(vRs14PackListDet) <= 0 Then
                m14PackListDet_OriValue_Sum = 0
            Else
                m14PackListDet_OriValue_Sum = Val(GetDsValue(vRs14PackListDet, "a"))
            End If
            vRs14PackListDet.Clear()
            vRs14PackListDet.Dispose()
        Catch ex As Exception
            m14PackListDet_OriValue_Sum = 0
            MsgBox("<z14Stock.m14PackListDet_OriValue_Sum> " & ex.Message)
        End Try
    End Function
    'finish
    Public Function m14PackListDet_ExpValue_Sum(ByVal pPackNo As String) As Double
        Try
            Dim vRs14PackListDet As New DataSet

            vRs14PackListDet = cls00Connection.getDataSet("SELECT SUM(ExpValue) as A FROM m14PackListDet WHERE PackNo = '" & cls00Regional.String_Filter(pPackNo) & "' ")

            If RowCount(vRs14PackListDet) <= 0 Then
                m14PackListDet_ExpValue_Sum = 0
            Else
                m14PackListDet_ExpValue_Sum = Val(GetDsValue(vRs14PackListDet, "a"))
            End If
            vRs14PackListDet.Clear()
            vRs14PackListDet.Dispose()
        Catch ex As Exception
            m14PackListDet_ExpValue_Sum = 0
            MsgBox("<z14Stock.m14PackListDet_ExpValue_Sum> " & ex.Message)
        End Try
    End Function
    'finish
    Public Function m14PackListDet_Synchronize(ByVal pPackNo As String, ByVal pItemNo As String,
         ByVal pCartonIDnew As String, ByVal pCartonIDold As String, ByVal pQty As Double, ByVal pTable As String,
         Optional ByVal pItemCode As Double = 0) As Boolean
        Try
            m14PackListDet_Synchronize = False
            'Create New Carton if not exist
            If m14PackListCarton_Exist(pPackNo, pCartonIDnew, pTable) = False Then
                Call m14PackListCarton_Insert(pPackNo, pCartonIDnew, pItemNo, pQty, pTable)
            Else
                Call m14PackListCarton_Update(pPackNo, pCartonIDnew, pItemNo, pQty, pTable)
            End If

            'Delete Old Carton Item if exist
            If pCartonIDold <> pCartonIDnew Then
                If m14PackListCartonItem_Exist(pPackNo, pItemNo, pCartonIDold, pTable) = True Then
                    Call m14PackListCartonItem_Delete(pPackNo, pItemNo, pCartonIDold, pTable)
                End If
            End If

            If m14PackListCartonItem_Exist(pPackNo, pItemNo, pCartonIDnew, pTable, pItemCode) = True Then
                'Update New Carton Item if exist
                Call m14PackListCartonItem_Update(pPackNo, pItemNo, pCartonIDnew, pQty, pTable, pItemCode)
            Else
                'Add in the New Carton Item
                Call m14PackListCartonItem_Insert(pPackNo, pItemNo, pCartonIDnew, pQty, pTable, pItemCode)
            End If
            m14PackListDet_Synchronize = True
        Catch ex As Exception
            m14PackListDet_Synchronize = False
            MsgBox("<z14Stock.m14PackListDet_ExpValue_Sum> " & ex.Message)
        End Try
    End Function
    'finish
    Public Function m14StockPack_PackQty(ByVal pStockID As String, ByVal pPackID As String) As Double
        Try
            Dim LAstockPack As New DataSet
            LAstockPack = cls00Connection.getDataSet("SELECT SUM(PackQty) as SumPackQty FROM m14StockPack WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' " &
                    "AND PackID = '" & cls00Regional.String_Filter(pPackID) & "' ")
            If RowCount(LAstockPack) <= 0 Then
                m14StockPack_PackQty = 0
            Else
                m14StockPack_PackQty = Val(GetDsValue(LAstockPack, "SumPackQty"))
            End If
            LAstockPack.Clear()
            LAstockPack.Dispose()
        Catch ex As Exception
            m14StockPack_PackQty = 0
            MsgBox("<z14Stock.m14StockPack_PackQty> " & ex.Message)
        End Try
    End Function
    'finish
    Public Function m14PackListCarton_Insert(ByVal pPackNo As String, ByVal pCartonID As String,
                                        ByVal pItemNo As String, ByVal pItemQty As Double, ByVal pTable As String) As Boolean
        Try
            m14PackListCarton_Insert = False
            'Get No. of Cartons
            Dim LSpackid As String, LSsub As String
            Dim LNitemQty As Double, LNpackQty As Double, LNcartonNo As Double

            LSpackid = Left(pCartonID, Len(pCartonID) - 4)
            LSsub = Right(pCartonID, 3)

            LNitemQty = pItemQty
            LNpackQty = m14StockPack_PackQty(pItemNo, LSpackid)
            If LNpackQty <> 0 Then
                LNcartonNo = cls00Regional.Number_Round(LNitemQty / LNpackQty, 0)
            End If

            cls00Connection.UpdateData("INSERT INTO m14PackListCarton" & pTable & " (PackNo,        CartonID," &
                "Lenth,     Breath,     Height," &
                "Volume,    VolFactor,  Weight,     Description, " &
                "CartonNo) " & _
 _
                "SELECT                 '" & cls00Regional.String_Filter(pPackNo) & "',   PackID + '-' + Sub," &
                "Length,    Breadth,    Height," &
                "Volume,    VolFactor,  Weight,     Description, " &
                "Qty * " & LNcartonNo & " " & _
 _
                "FROM m14StockPack WHERE StockID = '" & cls00Regional.String_Filter(pItemNo) & "' " &
                "AND PackID = '" & cls00Regional.String_Filter(LSpackid) & "' ")
            m14PackListCarton_Insert = True
        Catch ex As Exception
            m14PackListCarton_Insert = False
            MsgBox("<z14Stock.m14PackListCarton_Insert> " & ex.Message)
        End Try
    End Function
    'finish
    Public Function m14PackListCarton_Update(ByVal pPackNo As String, ByVal pCartonID As String,
                                        ByVal pItemNo As String, ByVal pItemQty As Double, ByVal pTable As String) As Boolean
        Try
            m14PackListCarton_Update = False

            'Get No. of Cartons
            Dim LSpackid As String, LSsub As String
            Dim LNitemQty As Double, LNpackQty As Double, LNcartonNo As Double

            LSpackid = Left(pCartonID, Len(pCartonID) - 4)
            LSsub = Right(pCartonID, 3)

            LNitemQty = pItemQty
            LNpackQty = m14StockPack_PackQty(pItemNo, LSpackid)
            LNcartonNo = cls00Regional.Number_Round(LNitemQty / LNpackQty, 0)


            cls00Connection.UpdateData("UPDATE m14PackListCarton" & pTable & " SET CartonNo = " & LNcartonNo &
                " WHERE PackNo = '" & cls00Regional.String_Filter(pPackNo) & "' " &
                " AND CartonID LIKE '" & cls00Regional.String_Filter(LSpackid) & "-___' ")

            m14PackListCarton_Update = True

        Catch ex As Exception
            m14PackListCarton_Update = False
            MsgBox("<z14Stock.m14PackListCarton_Update> " & ex.Message)
        End Try
    End Function
    'finish
    Public Function m14PackListCartonItem_Exist(ByVal pPackNo As String, ByVal pItemNo As String,
                                        ByVal pCartonID As String, ByVal pTable As String, Optional ByVal pItemCode As Double = 0) As Boolean
        Try
            Dim vRs14PackListCartonItem As New DataSet

            vRs14PackListCartonItem = cls00Connection.getDataSet("SELECT * FROM m14PackListCartonItem" & pTable & " WHERE PackNo = '" & cls00Regional.String_Filter(pPackNo) & "' " &
                    "AND CartonID = '" & cls00Regional.String_Filter(pCartonID) & "' AND ItemNo = '" & cls00Regional.String_Filter(pItemNo) & "' " &
                    IIf(pItemCode = 0, "", " AND ItemCode = " & pItemCode & " "))

            If RowCount(vRs14PackListCartonItem) <= 0 Then
                m14PackListCartonItem_Exist = False
            Else
                m14PackListCartonItem_Exist = True
            End If
            vRs14PackListCartonItem.Clear()
            vRs14PackListCartonItem.Dispose()
        Catch ex As Exception
            m14PackListCartonItem_Exist = False
            MsgBox("<z14Stock.m14PackListCartonItem_Exist> " & ex.Message)
        End Try
    End Function
    'finish
    Public Function m14PackListCartonItem_Delete(ByVal pPackNo As String, ByVal pItemNo As String,
                                        ByVal pCartonID As String, ByVal pTable As String) As Boolean
        Try
            m14PackListCartonItem_Delete = False
            Dim LSpackid As String, LSsub As String

            LSpackid = Left(pCartonID, Len(pCartonID) - 4)
            LSsub = Right(pCartonID, 3)

            cls00Connection.UpdateData("DELETE FROM m14PackListCartonItem" & pTable & " WHERE " &
                "PackNo = '" & cls00Regional.String_Filter(pPackNo) & "' AND " &
                "ItemNo = '" & cls00Regional.String_Filter(pItemNo) & "' AND " &
                "CartonID LIKE '" & cls00Regional.String_Filter(LSpackid) & "-___' ")

        Catch ex As Exception
            m14PackListCartonItem_Delete = False
            MsgBox("<z14Stock.m14PackListCartonItem_Delete> " & ex.Message)
        End Try
    End Function
    'finish
    Public Function m14PackListCartonItem_Update(ByVal pPackNo As String, ByVal pItemNo As String,
                                        ByVal pCartonID As String, ByVal pQty As Double, ByVal pTable As String,
                                        Optional ByVal pItemCode As Double = 0) As Boolean
        Try
            Dim LSpackid As String, LSsub As String
            m14PackListCartonItem_Update = False
            LSpackid = Left(pCartonID, Len(pCartonID) - 4)
            LSsub = Right(pCartonID, 3)

            cls00Connection.UpdateData("UPDATE m14PackListCartonItem" & pTable & " SET Qty = " & pQty & " WHERE PackNo = '" & cls00Regional.String_Filter(pPackNo) &
                "' AND ItemNo = '" & cls00Regional.String_Filter(pItemNo) & "' AND CartonID = '" & cls00Regional.String_Filter(pCartonID) & "' " &
                IIf(pItemCode = 0, "", " AND ItemCode = " & pItemCode & " "))

            m14PackListCartonItem_Update = True

        Catch ex As Exception
            m14PackListCartonItem_Update = False
            MsgBox("<z14Stock.m14PackListCartonItem_Update> " & ex.Message)
        End Try
    End Function
    'finish
    Public Function m14PackListCartonItem_Insert(ByVal pPackNo As String, ByVal pItemNo As String,
                                        ByVal pCartonID As String, ByVal pQty As Double, ByVal pTable As String,
                                        Optional ByVal pItemCode As Double = 0) As Boolean
        Try
            Dim LSpackid As String, LSsub As String
            m14PackListCartonItem_Insert = False

            LSpackid = Left(pCartonID, Len(pCartonID) - 4)
            LSsub = Right(pCartonID, 3)

            cls00Connection.UpdateData("INSERT INTO m14PackListCartonItem" & pTable & " (PackNo,    ItemNo, ItemCode, " &
                "CartonID,              Qty," &
                "Description,           Descrip2) " & _
 _
                "SELECT '" & cls00Regional.String_Filter(pPackNo) & "',                   '" & cls00Regional.String_Filter(pItemNo) & "'," & pItemCode & "," &
                "PackID + '-' + Sub, " & pQty & ", " &
                "Description,           ''  " & _
 _
                "FROM m14StockPack WHERE StockID = '" & cls00Regional.String_Filter(pItemNo) & "' " &
                "AND PackID = '" & cls00Regional.String_Filter(LSpackid) & "' AND PackQty <> 0 ")


            cls00Connection.UpdateData("INSERT INTO m14PackListCartonItem" & pTable & " (PackNo,    ItemNo, ItemCode, " &
                "CartonID,              Qty," &
                "Description,           Descrip2) " & _
 _
                "SELECT '" & cls00Regional.String_Filter(pPackNo) & "','" & cls00Regional.String_Filter(pItemNo) & "'," & pItemCode & "," &
                "PackID + '-' + Sub,    0, " &
                "Description,           ''  " & _
 _
                "FROM m14StockPack WHERE StockID = '" & cls00Regional.String_Filter(pItemNo) & "' " &
                "AND PackID = '" & cls00Regional.String_Filter(LSpackid) & "' AND PackQty = 0 ")

            m14PackListCartonItem_Insert = True

        Catch ex As Exception
            m14PackListCartonItem_Insert = False
            MsgBox("<z14Stock.m14PackListCartonItem_Insert> " & ex.Message)
        End Try
    End Function
    'finish
    Public Function m14PackListCarton_Exist(ByVal pPackNo As String, ByVal pCartonID As String, ByVal pTable As String) As Boolean
        Try
            Dim vRs14PackListCarton As New DataSet

            vRs14PackListCarton = cls00Connection.getDataSet("SELECT * FROM m14PackListCarton" & pTable & " WHERE PackNo = '" & cls00Regional.String_Filter(pPackNo) & "' " &
                "AND CartonID = '" & cls00Regional.String_Filter(pCartonID) & "' ")

            If RowCount(vRs14PackListCarton) <= 0 Then
                m14PackListCarton_Exist = False
            Else
                m14PackListCarton_Exist = True
            End If
            vRs14PackListCarton.Clear()
            vRs14PackListCarton.Dispose()
        Catch ex As Exception
            m14PackListCarton_Exist = False
            MsgBox("<z14Stock.m14PackListDet_Synchronize> " & ex.Message)
        End Try
    End Function
    'finish
    Public Function m14StockPack_PackID_Exist(ByVal pStockID As String, ByVal pPackID As String,
        ByVal pSub As String) As Boolean
        Try
            Dim LSsql As String
            LSsql = "SELECT * FROM m14StockPack WHERE 1=1 "
            If pStockID <> "" Then LSsql = LSsql & " AND StockID = '" & cls00Regional.String_Filter(pStockID) & "' "
            LSsql = LSsql & " AND PackID = '" & cls00Regional.String_Filter(pPackID) & "' AND Sub = '" & cls00Regional.String_Filter(pSub) & "' "

            Dim vpRs14StockPackSel As New DataSet

            vpRs14StockPackSel = cls00Connection.getDataSet(LSsql)

            If RowCount(vpRs14StockPackSel) <= 0 Then
                m14StockPack_PackID_Exist = False
            Else
                m14StockPack_PackID_Exist = True
            End If
            vpRs14StockPackSel.Clear()
            vpRs14StockPackSel.Dispose()

        Catch ex As Exception
            m14StockPack_PackID_Exist = False
            MsgBox("<z14Stock.m14StockPack_PackID_Exist> " & ex.Message)
        End Try
    End Function
    'finish
    Public Function m14Stock_StLdgr(ByVal pStockID As String) As String
        Try
            Dim vRsTemp As New DataSet

            vRsTemp = cls00Connection.getDataSet("SELECT StLdgr FROM M14STOCK WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "'")
            If RowCount(vRsTemp) <= 0 Then
                m14Stock_StLdgr = ""
            Else
                m14Stock_StLdgr = GetDsValue(vRsTemp, "StLdgr")
            End If
            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            m14Stock_StLdgr = ""
            MsgBox("<z14Stock.m14Stock_StLdgr> " & ex.Message)
        End Try
    End Function
    'finish
    Public Function m14Stock_PartNo(ByVal pStockID As String) As String
        Try
            m14Stock_PartNo = ""
            Dim vRsTemp As New DataSet

            vRsTemp = cls00Connection.getDataSet("SELECT PArtNo FROM M14STOCK WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "'")
            If RowCount(vRsTemp) <= 0 Then
                If vpMod3404 AndAlso Trim(vpMainCompNo) <> "" Then
                    Dim strMainCompConn As String = cls00Connection.setConnStrReturn("", vpMainCompNo)
                    vRsTemp = cls00Connection.getDataSet("SELECT PArtNo FROM M14STOCK WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "'", strMainCompConn)

                    If RowCount(vRsTemp) > 0 Then
                        m14Stock_PartNo = GetDsValue(vRsTemp, "PartNo")
                    End If
                End If
            Else
                m14Stock_PartNo = GetDsValue(vRsTemp, "PartNo")
            End If
            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            m14Stock_PartNo = ""
            MsgBox("<z14Stock.m14Stock_PartNo> " & ex.Message)
        End Try
    End Function
    'finish
    Public Function m14Stock_StockID_ItemStatus(ByVal pStockID As String) As String
        m14Stock_StockID_ItemStatus = ""
        Try
            Dim vRsTemp As New DataSet

            vRsTemp = cls00Connection.getDataSet("SELECT ItemStatus FROM m14Stock WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "'")
            If RowCount(vRsTemp) = 0 Then
                m14Stock_StockID_ItemStatus = ""
            Else
                m14Stock_StockID_ItemStatus = GetDsValue(vRsTemp, "ItemStatus")
            End If
        Catch ex As Exception
            MsgBox("<z14Stock.m14Stock_StockID_ItemStatus> " & ex.Message)
        End Try
    End Function
    'finish
    Public Function m14Stock_SalesSuspend(ByVal pStockID As String) As String
        Try
            Dim vSql As String
            Dim vRsTemp As New DataSet

            vSql = "SELECT SalesSuspend FROM M14STOCK WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "'"
            vRsTemp = cls00Connection.getDataSet(vSql)

            If RowCount(vRsTemp) <= 0 Then
                m14Stock_SalesSuspend = ""
            Else
                m14Stock_SalesSuspend = GetDsValue(vRsTemp, "SalesSuspend")
            End If
            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            m14Stock_SalesSuspend = ""
            MsgBox("<z14Stock.m14Stock_SalesSuspend> " & ex.Message)
        End Try
    End Function
    'finish
    Public Function m14Stock_MinPrice(ByVal pStockID As String) As Double
        Try
            Dim vSql As String
            Dim vRsTemp As New DataSet

            vSql = "SELECT MinPrice FROM M14STOCK WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "'"
            vRsTemp = cls00Connection.getDataSet(vSql)

            If RowCount(vRsTemp) <= 0 Then
                m14Stock_MinPrice = 0
            Else
                m14Stock_MinPrice = Val(GetDsValue(vRsTemp, "MinPrice"))
            End If

            vRsTemp.Clear()
            vRsTemp.Dispose()

        Catch ex As Exception
            m14Stock_MinPrice = 0
            MsgBox("<z14Stock.m14Stock_SalesSuspend> " & ex.Message)
        End Try
    End Function
    'finish
    'finish [/WeeLip] ST201308-000111 04092013
    Public Function m14Stock_MaxPrice(ByVal pStockID As String) As Double
        Try
            Dim vSql As String
            Dim vRsTemp As New DataSet

            vSql = "SELECT MaxPrice FROM M14STOCK WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "'"
            vRsTemp = cls00Connection.getDataSet(vSql)

            If RowCount(vRsTemp) <= 0 Then
                m14Stock_MaxPrice = 0
            Else
                m14Stock_MaxPrice = Val(GetDsValue(vRsTemp, "MaxPrice"))
            End If

            vRsTemp.Clear()
            vRsTemp.Dispose()

        Catch ex As Exception
            m14Stock_MaxPrice = 0
            MsgBox("<z14Stock.m14Stock_SalesSuspend> " & ex.Message)
        End Try
    End Function
    '[WeeLip/] ST201308-000111
    'finish
    Public Function m14stock_MCMarkup(ByVal pStockID As String) As Double
        Try
            Dim vRsTemp As New DataSet
            vRsTemp = cls00Connection.getDataSet("SELECT MCostMarkup FROM M14STOCK WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "'")
            If RowCount(vRsTemp) <= 0 Then
                m14stock_MCMarkup = 0
            Else
                m14stock_MCMarkup = Val(GetDsValue(vRsTemp, "MCostMarkup"))
            End If
            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            m14stock_MCMarkup = 0
            MsgBox("<z14Stock.m14stock_MCMarkup> " & ex.Message)
        End Try
    End Function
    'finish
    Public Sub m14StockLocation_OnHand_Kitting(ByVal pStockID As String,
                                    ByVal pLocation As String,
                                    ByVal pStkLoca As String,
                                    ByVal pQty As Double,
                                    Optional ByVal pDate As String = "")
        Try
            Dim vRsTemp As New DataSet
            vRsTemp = cls00Connection.getDataSet("SELECT A.*,B.KittingID,B.DeductQty FROM m14Stock A,m14Kitting B " &
                "WHERE A.StockID=B.KittingID AND B.StockID = '" & cls00Regional.String_Filter(pStockID) & "' ")

            With vRsTemp
                For i = 0 To RowCount(vRsTemp) - 1
                    Call m14StockLocation_OnHand(Trim$(GetDsValue(vRsTemp, "KittingID", i)), pLocation, pStkLoca,
                        Val(GetDsValue(vRsTemp, "AvgCost", i)) * Val(GetDsValue(vRsTemp, "DeductQty", i)) * pQty,
                        Val(GetDsValue(vRsTemp, "DeductQty", i)) * pQty, New DataSet, False, , , pDate)
                Next i
                vRsTemp.Clear()
                vRsTemp.Dispose()
            End With
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    'finish
    Public Function m14Stock_IsKitting(ByVal pStockID As String) As Boolean
        Try
            m14Stock_IsKitting = False
            If m14Stock_StockID_Exist(pStockID) = False Then Exit Function
            Using dsTmp As DataSet = cls00Connection.getDataSet("select KittingYN from m14stock where stockid='" & cls00Regional.String_Filter(pStockID) & "'")
                If Not GetDsValue(dsTmp, "KittingYN").Equals("Y") Then Exit Function
            End Using
            If m14Kitting_Exist(pStockID) = False Then Exit Function

            m14Stock_IsKitting = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    'finish
    Public Function m14Kitting_Exist(ByVal pStockID As String, Optional ByVal pKittingID As String = "") As Boolean
        Try
            Dim vRsTemp As New DataSet, vSql As String

            vSql = "SELECT 1 FROM m14Kitting WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' "
            If pKittingID <> "" Then
                vSql = vSql & " AND KittingID = '" & cls00Regional.String_Filter(pKittingID) & "' "
            End If

            vRsTemp = cls00Connection.getDataSet(vSql)

            If RowCount(vRsTemp) <= 0 Then
                m14Kitting_Exist = False
            Else
                m14Kitting_Exist = True
            End If

            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    'finish
    Public Function m14Kitting_TotalCost(ByVal pStockID As String) As Double
        Try
            Dim vRsTemp As New DataSet, vSql As String

            vSql = "SELECT SUM(m14Kitting.DeductQty * m14Stock.AvgCost) as TotalCost FROM m14Kitting,m14Stock WHERE m14Kitting.KittingID=m14Stock.StockID AND " &
                "m14Kitting.StockID = '" & cls00Regional.String_Filter(pStockID) & "' "

            vRsTemp = cls00Connection.getDataSet(vSql)

            If RowCount(vRsTemp) <= 0 Then
                m14Kitting_TotalCost = 0
            Else
                m14Kitting_TotalCost = Val(GetDsValue(vRsTemp, "TotalCost"))
            End If
            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function m14Stock_SerialNoStockMatching(ByVal pVoucherNum As String) As Integer
        m14Stock_SerialNoStockMatching = 0
        Dim dsTemp As New DataSet
        dsTemp = cls00Connection.getDataSet("SELECT TOP 1 A.*, B.IDNo from m02SalesDet A Inner Join m14Stock C On A.RefType=C.StockID LEFT OUTER JOIN m02SalesDetItem B ON A.CODE = B.SalesDetSQL WHERE A.VoucherNumber='" & pVoucherNum & "' AND IsNull(b.IDNo,'')='' AND A.SubCode='STCK' And C.UniqueID='Y' ")

        If RowCount(dsTemp) > 0 Then
            m14Stock_SerialNoStockMatching = Val(GetDsValue(dsTemp, "CODE"))
            vpRefType = GetDsValue(dsTemp, "Sequence")
            vpRefType2 = GetDsValue(dsTemp, "RefType")
        End If
    End Function

    Public Function m14Stock_GetStockIDBySerialNo(ByVal pSerialNo As String) As String
        m14Stock_GetStockIDBySerialNo = ""

        Dim dsTmp As DataSet = cls00Connection.getDataSet("select * from m14StockItem where IDNo='" & cls00Regional.String_Filter(pSerialNo) & "'")
        If RowCount(dsTmp) > 0 Then
            m14Stock_GetStockIDBySerialNo = GetDsValue(dsTmp, "StockID")
            vpRefType = GetDsValue(dsTmp, "Status")
        End If
        dsTmp.Clear()
        dsTmp.Dispose()
    End Function

    Public Function m14Stock_GetStockIDByBarcode(ByVal pBarcode As String) As String
        m14Stock_GetStockIDByBarcode = ""

        Dim dsTmp As DataSet = cls00Connection.getDataSet("select * from m14Stock where Barcode='" & cls00Regional.String_Filter(pBarcode) & "'")
        If RowCount(dsTmp) > 0 Then
            m14Stock_GetStockIDByBarcode = GetDsValue(dsTmp, "StockID")
        End If
        dsTmp.Clear()
        dsTmp.Dispose()
    End Function

    Public Function m14Stock_getMostSimilarStockID(ByVal pStockID As String) As String
        m14Stock_getMostSimilarStockID = ""

        Dim dsTmp As DataSet = New DataSet
        Try

            Dim strSql As String = "Select * from m14Stock where 1=1 "
            Dim strCondition As String = ""

            For i = 0 To pStockID.Length
                strCondition = ""

                strCondition = strCondition & " AND ( StockID LIKE N'%" & cls00Regional.String_Filter(RTrim(pStockID)) & "%' "

                If vppStockSearchPartNo Then
                    strCondition = strCondition & " or  PartNo LIKE N'%" & cls00Regional.String_Filter(pStockID) & "%' "
                End If
                If vppStockSearchDescription Then
                    strCondition = strCondition & " or  Descrip1 LIKE N'%" & cls00Regional.String_Filter(pStockID) & "%' "
                End If
                strCondition = strCondition & ")"

                dsTmp = cls00Connection.getDataSet(strSql & strCondition)
                If RowCount(dsTmp) > 0 Then
                    m14Stock_getMostSimilarStockID = Strings.Left(pStockID, pStockID.Length - i)
                    Exit For
                End If
            Next
        Catch ex As Exception
            MsgBox("<z14Stock.m14Stock_getMostSimilarStockID> " & ex.Message)
        Finally
            dsTmp.Clear()
            dsTmp.Dispose()
        End Try
    End Function

    Public Function getStockIDByUniqueCode(ByVal pIdNo As String, ByVal pStockID As String, ByVal pUniqueCode As Integer) As Boolean
        getStockIDByUniqueCode = False

        Dim dsTemp As New DataSet
        dsTemp = cls00Connection.getDataSet("select code from m14stockitem where idno='" & pIdNo & "' and stockid='" & pStockID & "' and code=" & pUniqueCode)

        If RowCount(dsTemp) > 0 Then
            getStockIDByUniqueCode = True
        End If
    End Function

    Public Function checkStockIDByLocation(ByVal pUniqueCode As Integer, ByVal pLocation As String, ByVal pStkLoca As String) As Boolean
        checkStockIDByLocation = False

        Dim dsTemp As New DataSet
        dsTemp = cls00Connection.getDataSet("select code from m14stockitem where code=" & pUniqueCode & " and location='" & cls00Regional.String_Filter(pLocation) & "' and stkloca='" & cls00Regional.String_Filter(pStkLoca) & "' ")

        If RowCount(dsTemp) > 0 Then
            checkStockIDByLocation = True
        End If
    End Function

    Public Function m14Stock_AddKitTransaction(ByVal pWkOrder As String, ByVal pRefNo As String, ByVal pAction1 As String, ByVal pTransDate As String, ByVal pIssueOut As Decimal) As Boolean
        m14Stock_AddKitTransaction = False
        Try
            Dim dsLength As New DataSet
            dsLength = pGetTableFields("m14KitTransaction", vpConnStr)
            Dim sqlStr As String
            sqlStr = "insert into m14KitTransaction(WkOrder,RefNo,Action1,TransDate,IssueOut)values("
            sqlStr = sqlStr & "N'" & Strings.Left(cls00Regional.String_Filter(pWkOrder), pGetFieldLength(dsLength, "WkOrder")) & "',"
            sqlStr = sqlStr & "N'" & Strings.Left(cls00Regional.String_Filter(pRefNo), pGetFieldLength(dsLength, "RefNo")) & "',"
            sqlStr = sqlStr & "N'" & Strings.Left(cls00Regional.String_Filter(pAction1), pGetFieldLength(dsLength, "Action1")) & "',"
            sqlStr = sqlStr & IIf(IsDate(pTransDate), "convert(datetime,'" & Now.ToString("dd/MM/yyyy HH:mm") & "',103),", "null,")
            sqlStr = sqlStr & pIssueOut
            sqlStr = sqlStr & ")"
            cls00Connection.UpdateData(sqlStr)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function RecalcUnPostInv(ByVal pStockID As String) As Decimal
        Try
            Dim dsTmp As DataSet = cls00Connection.getDataSet("select sum(B.Quantity) as UnPostInv from m02Sales A inner join m02SalesDet B on A.VoucherNumber=B.VoucherNumber where A.PostStatus='O' and B.SubCode='STCK' AND B.RefType='" & cls00Regional.String_Filter(pStockID) & "'")
            RecalcUnPostInv = Val(GetDsValue(dsTmp, "UnPostInv"))
            cls00Connection.UpdateData("update m14Stock set OpenInvQty=" & RecalcUnPostInv & " where StockID='" & cls00Regional.String_Filter(pStockID) & "'")
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Sub GetStkLock(pStkID As String, ByRef pLockLocation As Boolean, ByRef pLockStkLoca As Boolean)
        If pStkID = "" Then Exit Sub
        Using dsStk = cls00Connection.getDataSet("Select isnull(LockLocation,'') LockLocation,Isnull(LockStkLoca,'') LockStkLoca from m14Stock_Ext01 where StockID='" & pStkID & "'")
            If RowCount(dsStk) > 0 Then
                pLockLocation = IIf(GetDsValue(dsStk, "LockLocation") = "True", 1, 0)
                pLockStkLoca = IIf(GetDsValue(dsStk, "LockStkLoca") = "True", 1, 0)
            End If
        End Using
    End Sub
    Public Function pValidateStockID(pStockID As String) As String
        SyncLock pStockID
            If vppStockIDOnlyAllowCharacterAndNumbers Then
                If System.Text.RegularExpressions.Regex.IsMatch(pStockID, "[^a-zA-Z0-9\b]") Then
                    pStockID = System.Text.RegularExpressions.Regex.Replace(pStockID, "[^a-zA-Z0-9\b]", "")
                End If
            Else
                If vppStockIDNotAllowSpaces Then
                    If pStockID.Contains(" ") Then
                        pStockID = pStockID.Replace(" ", "")
                    End If
                End If
                If vppStockIDNotAllowHyphens Then
                    If pStockID.Contains("-") Then
                        pStockID = pStockID.Replace("-", "")
                    End If
                End If
            End If
            pValidateStockID = pStockID
        End SyncLock
    End Function
    Public Function pValidatePartNo(pPartNo As String) As String
        SyncLock pPartNo
            If vppPartNoOnlyAllowCharacterAndNumbers Then
                If System.Text.RegularExpressions.Regex.IsMatch(pPartNo, "[^a-zA-Z0-9\b]") Then
                    pPartNo = System.Text.RegularExpressions.Regex.Replace(pPartNo, "[^a-zA-Z0-9\b]", "")
                End If
            Else
                If vppPartNoNotAllowSpaces Then
                    If pPartNo.Contains(" ") Then
                        pPartNo = pPartNo.Replace(" ", "")
                    End If
                End If
                If vppPartNoNotAllowHyphens Then
                    If pPartNo.Contains("-") Then
                        pPartNo = pPartNo.Replace("-", "")
                    End If
                End If
            End If
            pValidatePartNo = pPartNo
        End SyncLock
    End Function

    ''' <summary>
    ''' Return Price Level PriceA, PriceB etc if available
    ''' </summary>
    ''' <param name="pStockID"></param>
    ''' <param name="pPriceLevel"></param>
    ''' <returns></returns>
    Public Function pStockPriceByLevel(pStockID As String, pPriceLevel As String) As Decimal
        pStockPriceByLevel = 0
        Try
            If pStockID = "" Then Exit Function
            Dim sqlString As String = ""
            If pPriceLevel = "" Or pPriceLevel = "L" Then
                sqlString = "Select PosPrice As Price from m14Stock where StockID='" & cls00Regional.String_Filter(pStockID) & "'"
            Else
                sqlString = "Select Price" & pPriceLevel & " As Price from m14Stock where StockID='" & cls00Regional.String_Filter(pStockID) & "'"
            End If

            Using dsStk = cls00Connection.getDataSet(sqlString)
                If RowCount(dsStk) > 0 Then
                    Return CDec(Format2Value(GetDsValue(dsStk, "Price")))
                End If
            End Using
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Sub LockStockPeriod(ByVal period As String)
        Dim strSql As String = "UPDATE m02Period SET APLOCK='Y', APLOCKE='Y', ARLOCK='Y', ARLOCKE='Y', 
                                                     GRNLOCK='Y', GRNLOCKE='Y', GTNLOCK='Y', GTNLOCKE='Y', 
                                                     STCKADJLOCK='Y', STCKADJLOCKE='Y', STCKINLOCK='Y', STCKOUTLOCK='Y' WHERE CalendarPeriod='" & cls00Regional.String_Filter(period) & "'"

        cls00Connection.UpdateData(strSql)

        If vppSysEventLog = "Y" Then
            Call cls07Maintain.EventLog_Insert(vpStaffId, "PERIOD", period, "LOCK", Now, 0, 0, 0, "", "STOCK CLOSING")
        End If

    End Sub
    ''' <summary>
    ''' Return Supplier minimum order quantity
    ''' </summary>
    ''' <param name="pStockID"></param>
    ''' <param name="pVendorID"></param>
    ''' <param name="pQuoteDate"></param>
    ''' <returns></returns>
    Public Function SupplierMinimumOrderQty(pStockID As String, pVendorID As String, Optional pQuoteDate As String = "") As Decimal
        Dim str = "Select * from m12MaterialQuote where Status='A' AND StockID='" & pStockID & "' and SupplierCode='" & pVendorID & "'"
        If pQuoteDate <> "" AndAlso IsDate(pQuoteDate) Then
            str = str & " And isnull(QuoteDate,'') <= convert(date,'" & pQuoteDate & "',103) And isnull(ValidToDate,'') >=convert(date,'" & pQuoteDate & "',103)"
        End If
        Using dsMOQ = cls00Connection.getDataSet(str)
            If RowCount(dsMOQ) > 0 Then
                Return CDec(Format2Value(GetDsValue(dsMOQ, "MinimumOrder")))
            End If
        End Using
        Return 0
    End Function
    Public Function SupplierMultiplyOrderQty(pStockID As String, pVendorID As String, Optional pQuoteDate As String = "") As Decimal
        Dim str = "Select * from m12MaterialQuote where Status='A' AND StockID='" & pStockID & "' and SupplierCode='" & pVendorID & "'"
        If pQuoteDate <> "" AndAlso IsDate(pQuoteDate) Then
            str = str & " And isnull(QuoteDate,'') <= convert(date,'" & pQuoteDate & "',103) And isnull(ValidToDate,'') >=convert(date,'" & pQuoteDate & "',103)"
        End If
        Using dsMOQ = cls00Connection.getDataSet(str)
            If RowCount(dsMOQ) > 0 Then
                Return CDec(Format2Value(GetDsValue(dsMOQ, "MultiplyOrderQty")))
            End If
        End Using
        Return 0
    End Function

    Public Sub ProcessFamilyID(ByVal tableName As String, ByVal fieldStockID As String, ByVal fieldOrigStockID As String)

        Dim strSql As String = "INSERT INTO m14Stock(STOCKID, PARTNO, ISSTOCK, GSTTYPE, PROJCOSTTP, UniqueID, 
                BarCode, AutoPoYN, SalesSuspend, KittingYN, IsNewStock, WS, MultiplyOrderQty, StaffID, EntryDate, LastAddEditStaff, LastAddEdit)
            SELECT DISTINCT A." & fieldStockID & ", A." & fieldStockID & ", 'Y', 'Y', 'MAT', 'N',
                A." & fieldStockID & ", 'N', 'N', 'N', 1, 'O', 1, '" & cls00Regional.String_Filter(vpStaffId) & "', GetDate(), '" & cls00Regional.String_Filter(vpStaffId) & "', GetDate()
            FROM " & tableName & " A LEFT OUTER JOIN m14Stock B ON A." & fieldStockID & "=B.StockID WHERE B.CODE Is Null"
        cls00Connection.UpdateData(strSql)

        strSql = "INSERT INTO m14Stock(STOCKID, PARTNO, ISSTOCK, GSTTYPE, PROJCOSTTP, UniqueID, 
                BarCode, AutoPoYN, SalesSuspend, KittingYN, IsNewStock, WS, MultiplyOrderQty, StaffID, EntryDate, LastAddEditStaff, LastAddEdit)
            SELECT DISTINCT A." & fieldOrigStockID & ", A." & fieldOrigStockID & ", 'Y', 'Y', 'MAT', 'N',
                A." & fieldOrigStockID & ", 'N', 'N', 'N', 1, 'O', 1, '" & cls00Regional.String_Filter(vpStaffId) & "', GetDate(), '" & cls00Regional.String_Filter(vpStaffId) & "', GetDate()
            FROM " & tableName & " A LEFT OUTER JOIN m14Stock B ON A." & fieldOrigStockID & "=B.StockID WHERE B.CODE Is Null"
        cls00Connection.UpdateData(strSql)

        Call cls00Common.ProcessNullFieldForTodayAddRecord("m14Stock", "EntryDate", vpConnStr)

        strSql = "UPDATE A SET A.FamilyID=() FROM m14Stock A 
            WHERE A.FamilyID IN (SELECT FamilyID FROM " & tableName & " A INNER JOIN m14Stock B ON )"

        Using dsTmp As DataSet = cls00Connection.getDataSet("
            SELECT DISTINCT " & fieldStockID & ", " & fieldOrigStockID & "
            FROM " & tableName & " A 
			WHERE A." & fieldOrigStockID & "<>''")

            Dim lsFamily As New List(Of List(Of String))

            For i = 0 To RowCount(dsTmp) - 1

                ' need retrieve data for each row, should consider the dirty data
                Dim refType As String = GetDsValue(dsTmp, fieldStockID, i)
                Dim origRefType As String = GetDsValue(dsTmp, fieldOrigStockID, i)

                Dim familyID As String = cls00Common.pGetFiledValue("m14Stock", "FamilyID", "StockID", refType, vpConnStr)
                Dim origFamilyID As String = cls00Common.pGetFiledValue("m14Stock", "FamilyID", "StockID", origRefType, vpConnStr)

                If Not origFamilyID.Equals(String.Empty) Then
                    cls00Connection.UpdateData("
                        UPDATE m14Stock SET FamilyID='" & cls00Regional.String_Filter(origFamilyID) & "' 
                        WHERE (FamilyID='" & cls00Regional.String_Filter(familyID) & "' AND FamilyID<>'') OR StockID='" & cls00Regional.String_Filter(refType) & "'")
                ElseIf Not familyID.Equals(String.Empty) Then
                    cls00Connection.UpdateData("
                        UPDATE m14Stock SET FamilyID='" & cls00Regional.String_Filter(familyID) & "' 
                        WHERE StockID='" & cls00Regional.String_Filter(origRefType) & "'")
                Else
                    cls00Connection.UpdateData("
                        UPDATE m14Stock SET FamilyID='" & cls00Regional.String_Filter(origRefType) & "' 
                        WHERE StockID IN ('" & cls00Regional.String_Filter(origRefType) & "', '" & cls00Regional.String_Filter(refType) & "')")
                End If

            Next

            cls00Connection.UpdateData("UPDATE m14Stock SET IsSuperseded=1 WHERE StockID IN (SELECT " & fieldOrigStockID & " FROM " & tableName & ")")

        End Using

    End Sub

#End Region

#Region "STOCK ONHAND"
    Public Function m14Stock_OnhandQty(ByVal pStockID As String) As Double
        m14Stock_OnhandQty = 0
        Try
            Dim dsTemp As New DataSet
            Dim strSql As String

            strSql = "SELECT OnHand FROM m14Stock WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' "

            dsTemp = cls00Connection.getDataSet(strSql)

            If RowCount(dsTemp) = 0 Then
                m14Stock_OnhandQty = 0
            Else
                m14Stock_OnhandQty = Val(GetDsValue(dsTemp, "OnHand"))
            End If

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14Stock_OnhandQty> " & ex.Message)
        End Try
    End Function

    Public Function m14StockOnhand_OnHand(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String, Optional ByVal pChkGroup As Boolean = False) As Double
        m14StockOnhand_OnHand = 0
        Try
            Dim dsTemp As New DataSet
            Dim strSql As String

            If pChkGroup = False Then   'Get the stock id's onhand
                strSql = "SELECT OnHand FROM m14StockOnhand WHERE " &
                    "   StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                    "   Location = '" & cls00Regional.String_Filter(pLocation) & "' AND " &
                    "   StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' "
            Else                        'Get the stock group's onhand
                strSql = "SELECT SUM(A.OnHand) as OnHand FROM m14StockOnhand A, m14Stock B WHERE " &
                    "   A.StockID = B.StockID AND " &
                    "   B.StkGroup = '" & cls00Regional.String_Filter(m14Stock_StkGroup(pStockID)) & "' AND " &
                    "   A.Location = '" & cls00Regional.String_Filter(pLocation) & "' AND " &
                    "   A.StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' "
            End If

            dsTemp = cls00Connection.getDataSet(strSql)

            If RowCount(dsTemp) = 0 Then
                m14StockOnhand_OnHand = 0
            Else
                m14StockOnhand_OnHand = Val(GetDsValue(dsTemp, "OnHand"))
            End If

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14StockOnhand_OnHand> " & ex.Message)
        End Try
    End Function

    Public Function m14StockOnhandMax_PromptQty(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String, Optional ByVal pChkGroup As Boolean = False) As Double
        m14StockOnhandMax_PromptQty = 0
        Try
            Dim dsTemp As New DataSet

            If pChkGroup = False Then       'Check by the Stock ID
                dsTemp = cls00Connection.getDataSet("SELECT PromptQty FROM m14StockOnhandMax WHERE " &
                    "StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                    "Location = '" & cls00Regional.String_Filter(pLocation) & "' AND " &
                    "StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' ORDER BY Code DESC ")
            Else                            'Check by the stock id's stock group
                dsTemp = cls00Connection.getDataSet("SELECT A.PromptQty FROM m14StockOnhandMax A, m14Stock B WHERE " &
                    "A.StockID = B.StockID AND " &
                    "B.StkGroup = '" & cls00Regional.String_Filter(m14Stock_StkGroup(pStockID)) & "' AND " &
                    "A.Location = '" & cls00Regional.String_Filter(pLocation) & "' AND " &
                    "A.StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' AND " &
                    "A.chkGroup = 1 ORDER BY A.Code DESC ")
            End If

            If RowCount(dsTemp) = 0 Then
                m14StockOnhandMax_PromptQty = 0
            Else
                m14StockOnhandMax_PromptQty = Val(GetDsValue(dsTemp, "PromptQty"))
            End If

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14StockOnhandMax_PromptQty> " & ex.Message)
        End Try
    End Function

    Public Function m14StockOnhand_CutOffQty(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String, ByVal pCutOffDate As String, ByVal pQtyDiff As Double, ByVal pDateDiff As String) As Double
        m14StockOnhand_CutOffQty = pQtyDiff
        Try
            If Not IsDate(pCutOffDate) Then Exit Function

            Dim dsTemp As New DataSet
            Dim strSql As String

            strSql = "SELECT SUM(ISNULL(QtyIN,0))-SUM(ISNULL(QtyOut,0)) as A FROM m14StockTrans WHERE " &
                "   StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                "   Location = '" & cls00Regional.String_Filter(pLocation) & "' AND " &
                "   StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' AND " &
                "   CONVERT(Date, Trdate ,103)  <= CONVERT(Date,'" & pCutOffDate & "',103) "
            If IsDate(pDateDiff) Then
                strSql = strSql & " AND  CONVERT(Date, Trdate ,103)  > CONVERT(Date,'" & pDateDiff & "',103) "
            End If

            dsTemp = cls00Connection.getDataSet(strSql)

            If RowCount(dsTemp) = 0 Then
                m14StockOnhand_CutOffQty = pQtyDiff
            Else
                m14StockOnhand_CutOffQty = pQtyDiff + Val(GetDsValue(dsTemp, "A"))
            End If

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14StockOnhand_CutOffQty> " & ex.Message)
        End Try
    End Function

    ''' <summary>
    ''' When Init Date lead to Cut Off Avg Cost changing issue, refer to Task 201912-143
    ''' </summary>
    ''' <param name="pStockID"></param>
    ''' <param name="pLocation"></param>
    ''' <param name="pStkLoca"></param>
    ''' <param name="pCutOffDate"></param>
    ''' <param name="pDateDiff"></param>
    ''' <returns></returns>
    Public Function m14StockOnHand_CutOffAvgCost(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String, ByVal pCutOffDate As String, ByVal pDateDiff As String) As Double
        m14StockOnHand_CutOffAvgCost = 0
        Try
            If Not IsDate(pCutOffDate) Then Exit Function

            Dim dsTemp As New DataSet
            Dim strSql As String

            strSql = "SELECT * FROM m14StockTrans WHERE Code = (SELECT Top 1 Code FROM m14StockTrans " _
                 & "WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' " _
                 & "AND TrType <> 'STID' " _
                 & "AND CONVERT(Date, Trdate ,103) <= CONVERT(Date, '" & pCutOffDate & "', 103) "
            If IsDate(pDateDiff) Then
                strSql = strSql & "AND CONVERT(Date, Trdate ,103) > CONVERT(Date, '" & pDateDiff & "', 103) "
            End If
            If Not vppIncludeCostFromGTN Then
                strSql = strSql & "AND TrType <> 'GTOT' AND TrType <> 'GTIN'"
            End If
            strSql = strSql & " Order By TRDATE DESC, CODE DESC) "

            dsTemp = cls00Connection.getDataSet(strSql)

            If RowCount(dsTemp) = 0 Then
                m14StockOnHand_CutOffAvgCost = Format2Value(cls00Common.pGetFiledValue("m14Stock", "AVGCOST", "StockID", pStockID, vpConnStr))
            Else
                m14StockOnHand_CutOffAvgCost = Val(GetDsValue(dsTemp, "UAvgCost"))
            End If

            dsTemp.Clear()
            dsTemp.Dispose()
            Exit Function
        Catch ex As Exception
            MsgBox("<z14Stock.m14StockOnHand_CutOffAvgCost> " & ex.Message)
        End Try
    End Function

    Public Function m14StockOnHand_CutOffAvgCostNoACM(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String, ByVal pCutOffDate As String, ByVal pDateDiff As String) As Double 'Get AvgCost_NoACM at a point of time(CutOffDate)
        m14StockOnHand_CutOffAvgCostNoACM = 0
        Try
            If Not IsDate(pCutOffDate) Then Exit Function

            Dim dsTemp As New DataSet
            Dim strSql As String

            strSql = "SELECT * FROM m14StockTrans WHERE Code = (SELECT TOP 1 Code FROM m14StockTrans " _
                 & "WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "' " _
                 & "AND TrType <> 'STID' " _
                 & "AND CONVERT(Date, Trdate ,103)  <= CONVERT(Date, '" & pCutOffDate & "', 103) "
            If IsDate(pDateDiff) Then
                strSql = strSql & "AND CONVERT(Date, Trdate ,103)  > CONVERT(Date , '" & pDateDiff & "', 103) "
            End If
            If Not vppIncludeCostFromGTN Then
                strSql = strSql & "AND TrType <> 'GTOT' AND TrType <> 'GTIN' "
            End If
            strSql = strSql & " Order By TRDATE DESC, CODE DESC) "
            dsTemp = cls00Connection.getDataSet(strSql)

            If RowCount(dsTemp) = 0 Then
                m14StockOnHand_CutOffAvgCostNoACM = Format2Value(cls00Common.pGetFiledValue("m14Stock", "AVGCOST_NoACM", "StockID", pStockID, vpConnStr))
            Else
                m14StockOnHand_CutOffAvgCostNoACM = Val(GetDsValue(dsTemp, "UAvgCost_NoACM"))
            End If

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14StockOnHand_CutOffAvgCostNoACM> " & ex.Message)
        End Try
    End Function

    Public Function m14StockOnhand_CutOffLastCostIn(ByVal pStockID As String, ByVal pCutOffDate As String, ByVal pDateDiff As String) As Double
        m14StockOnhand_CutOffLastCostIn = 0
        Try
            If Not IsDate(pCutOffDate) Then Exit Function

            Dim dsTemp As New DataSet
            Dim strSql As String

            strSql = "SELECT TOP 1 B.UnitPr FROM m14GRN A, m14GRNDet B where A.GRNote = B.GRNote " &
                   " AND (A.Status = 'P' or A.Status = 'M') and B.StockID = '" & cls00Regional.String_Filter(pStockID) & "' and " &
                   " CONVERT(Date,  A.GRDate ,103)    <= CONVERT(Date,'" & pCutOffDate & "',103) "

            If IsDate(pDateDiff) Then
                strSql = strSql & " AND  CONVERT(Date,  A.GRDate ,103) > CONVERT(Date,'" & pDateDiff & "',103) "
            End If
            strSql = strSql & " ORDER BY A.GRDate DESC "

            dsTemp = cls00Connection.getDataSet(strSql)

            If RowCount(dsTemp) = 0 Then
                m14StockOnhand_CutOffLastCostIn = 0
            Else
                m14StockOnhand_CutOffLastCostIn = Val(GetDsValue(dsTemp, "UnitPr"))
            End If

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14StockOnhand_CutOffLastCostIn> " & ex.Message)
        End Try
    End Function
    '[CHRISTIAN] 20140224 ST201402-000014
    Public Function m14Stock_chkMinOnhand(ByVal pStockID As String) As Boolean
        m14Stock_chkMinOnhand = False
        Try
            Dim vSql As String
            Dim dsTemp As DataSet
            dsTemp = New DataSet

            vSql = "UPDATE m14Stock Set chkMinOnhand = 0 WHERE chkMinOnhand IS NULL AND " &
                    "StockID = '" & cls00Regional.String_Filter(pStockID) & "'"

            cls00Connection.UpdateData(vSql)

            dsTemp = cls00Connection.getDataSet("SELECT chkMinOnhand FROM m14Stock WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "'")
            If RowCount(dsTemp) = True Then
                m14Stock_chkMinOnhand = False
            ElseIf GetDsValue(dsTemp, "chkMinOnhand") = "" Then
                m14Stock_chkMinOnhand = False
            Else
                m14Stock_chkMinOnhand = GetDsValue(dsTemp, "chkMinOnhand")
            End If
            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14Stock_chkMinOnhand> " & ex.Message)
        End Try
    End Function
    '[CHRISTIAN] 20140224 ST201402-000014
    Public Function m14Stock_MinOnhand(ByVal pStockID As String) As Double
        m14Stock_MinOnhand = 0
        Try
            Dim vSql As String
            Dim dsTemp As DataSet
            dsTemp = New DataSet

            vSql = "UPDATE m14Stock Set MinOnhand = 0 WHERE MinOnhand IS NULL AND " &
                    "StockID = '" & cls00Regional.String_Filter(pStockID) & "'"

            cls00Connection.UpdateData(vSql)

            dsTemp = cls00Connection.getDataSet("SELECT MinOnhand FROM m14Stock WHERE StockID = '" & cls00Regional.String_Filter(pStockID) & "'")
            If RowCount(dsTemp) = 0 Then
                m14Stock_MinOnhand = 0
            Else
                m14Stock_MinOnhand = Val(GetDsValue(dsTemp, "MinOnHand"))
            End If
        Catch ex As Exception
            MsgBox("<z14Stock.m14Stock_MinOnhand> " & ex.Message)
        End Try
    End Function

    Public Sub m14Stock_ReEncryptStockOnhand(ByVal pStockID As String)
        Try
            Dim ds14Stock As DataSet = cls00Connection.getDataSet("select * from m14Stock where StockID='" & cls00Regional.String_Filter(pStockID) & "'")
            If RowCount(ds14Stock) > 0 Then
                Dim Onhand As Decimal = Val(GetDsValue(ds14Stock, "OnHand"))
                cls00Connection.UpdateData("update m14Stock set OnHandEncrypt='" & cls14Stock.QtyEncrypt(Onhand) & "' where StockID='" & cls00Regional.String_Filter(pStockID) & "'")
            End If

            ds14Stock.Clear()
            ds14Stock.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub m14Stock_AddIndentTransaction(ByVal pVoucherNumber As String, ByVal pSalesDate As String, ByVal pContactType As String, ByVal pCustCode As String,
                                             ByVal pCustName As String, ByVal pStockID As String, ByVal pUnitOriginal As Decimal, ByVal pQuantity As Decimal,
                                             ByVal pValueOriginal As Decimal, ByVal pCurrency As String, ByVal pSoCode As Decimal)
        Try
            Dim pOUnitPr As Decimal = 0, pOValue As Decimal = 0, pExchangeRate As Decimal = 0
            Dim pSoNo As String = ""

            Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m14StockIncomingDet WHERE SoSQLCode=" & pSoCode)
            If RowCount(dsTmp) > 0 Then
                pOUnitPr = Val(GetDsValue(dsTmp, "OUnitPr"))
                pOValue = Val(GetDsValue(dsTmp, "OValue"))
                pSoNo = GetDsValue(dsTmp, "SoNo")
                pExchangeRate = Val(GetDsValue(dsTmp, "ExchangeRate"))

                pOUnitPr = Math.Round(pExchangeRate * Val(pOUnitPr) + vpMini, 4)
                pOValue = Math.Round(pExchangeRate * Val(pOValue) + vpMini, 2)
            End If
            dsTmp.Clear()
            dsTmp.Dispose()

            Dim strSql As String = "insert into m14StockTrans(STOCKID, TRDATE, TRTYPE, CTYPE, CCODE, CNAME, QTYIN, QTYOUT, UAVGCOST, UCOST, TCOST, TPRICE, REFER, LOCATION, STKLOCA, STAFFID, DocRef, UAvgCost_NoACM, QtyBal, Currency, OrigUnitPrice) values(@STOCKID, @TRDATE, @TRTYPE, @CTYPE, @CCODE, @CNAME, @QTYIN, @QTYOUT, @UAVGCOST, @UCOST, @TCOST, @TPRICE, @REFER, @LOCATION, @STKLOCA, @STAFFID, @DocRef, @UAvgCost_NoACM, @QtyBal, @Currency, @OrigUnitPrice)"

            Dim conn As New SqlConnection(vpConnStr)
            conn.Open()

            ' Create Command  
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            ' Add Command Parameters 
            cmdSql.Parameters.Add(New SqlParameter("@STOCKID", SqlDbType.NVarChar)).Value = pStockID
            If IsDate(pSalesDate) Then
                cmdSql.Parameters.Add(New SqlParameter("@TRDATE", SqlDbType.DateTime)).Value = CDate(pSalesDate)
            Else
                cmdSql.Parameters.Add(New SqlParameter("@TRDATE", SqlDbType.DateTime)).Value = DBNull.Value
            End If
            cmdSql.Parameters.Add(New SqlParameter("@TRTYPE", SqlDbType.NVarChar)).Value = "STID"
            cmdSql.Parameters.Add(New SqlParameter("@CTYPE", SqlDbType.NVarChar)).Value = pContactType
            cmdSql.Parameters.Add(New SqlParameter("@CCODE", SqlDbType.NVarChar)).Value = pCustCode
            cmdSql.Parameters.Add(New SqlParameter("@CNAME", SqlDbType.NVarChar)).Value = pCustName
            cmdSql.Parameters.Add(New SqlParameter("@QTYIN", SqlDbType.Decimal)).Value = 0
            cmdSql.Parameters.Add(New SqlParameter("@QTYOUT", SqlDbType.Decimal)).Value = pQuantity
            cmdSql.Parameters.Add(New SqlParameter("@UAVGCOST", SqlDbType.Decimal)).Value = pOUnitPr
            cmdSql.Parameters.Add(New SqlParameter("@UCOST", SqlDbType.Decimal)).Value = pOUnitPr
            cmdSql.Parameters.Add(New SqlParameter("@TCOST", SqlDbType.Decimal)).Value = pOValue
            cmdSql.Parameters.Add(New SqlParameter("@TPRICE", SqlDbType.Decimal)).Value = pValueOriginal
            cmdSql.Parameters.Add(New SqlParameter("@REFER", SqlDbType.NVarChar)).Value = pVoucherNumber
            cmdSql.Parameters.Add(New SqlParameter("@Currency", SqlDbType.NVarChar)).Value = pCurrency
            cmdSql.Parameters.Add(New SqlParameter("@OrigUnitPrice", SqlDbType.Decimal)).Value = pUnitOriginal
            cmdSql.Parameters.Add(New SqlParameter("@LOCATION", SqlDbType.NVarChar)).Value = "INDENT"
            cmdSql.Parameters.Add(New SqlParameter("@STKLOCA", SqlDbType.NVarChar)).Value = "INDENT"
            cmdSql.Parameters.Add(New SqlParameter("@STAFFID", SqlDbType.NVarChar)).Value = vpStaffId
            cmdSql.Parameters.Add(New SqlParameter("@DocRef", SqlDbType.NVarChar)).Value = pSoNo
            cmdSql.Parameters.Add(New SqlParameter("@UAvgCost_NoACM", SqlDbType.Decimal)).Value = pOUnitPr
            cmdSql.Parameters.Add(New SqlParameter("@QtyBal", SqlDbType.Decimal)).Value = 0

            ' Execute Query
            cmdSql.ExecuteNonQuery()

            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub m14Stock_DeleteIndentTransaction(ByVal pVoucherNumber As String, ByVal pStockID As String)
        Try
            'cls00Connection.UpdateData("DELETE FROM m14StockTrans WHERE STOCKID=N'" & cls00Regional.String_Filter(pStockID) & "'
            '                            And REFER=N'" & cls00Regional.String_Filter(pVoucherNumber) & "' And TRTYPE=N'STID'")

            cls14StockTrans.m14Stock_DeleteTransaction(pVoucherNumber, pStockID)

        Catch ex As Exception
            Throw ex
        End Try
    End Sub

#End Region

#Region "STOCK PICK LIST"
    Public Function m14StkPickList_Exist(ByVal pVoucherNumber As String) As Boolean
        m14StkPickList_Exist = False

        Dim strSql As String = "", ds14PickList As DataSet = Nothing
        Try
            strSql = "SELECT VoucherNumber FROM m14StkPickList " _
                    & "WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' "
            ds14PickList = cls00Connection.getDataSet(strSql, vpConnStr)

            If ds14PickList.Tables(0).Rows.Count > 0 Then
                m14StkPickList_Exist = True
            End If
        Catch ex As Exception
            MsgBox("<z14Stock.m14StkPickList_Exist> " & ex.Message)
        End Try
    End Function

    Public Function m14StkPickList_Insert(ByVal pVoucherNumber As String, ByVal pPickListRef As String,
    ByVal pCustId As String, ByVal pCustName As String, ByVal pSourceDoc As String, ByVal pDeliveryAddress1 As String,
    ByVal pDeliveryAddress2 As String, ByVal pDeliveryAddress3 As String, ByVal pStaffId As String,
    ByVal pLocation As String, ByVal pSourceDocDate As String, ByVal pReadyStatus As String, ByVal pInCharge As String) As Boolean
        m14StkPickList_Insert = True

        Dim strSql As String = ""
        Try
            strSql = "INSERT INTO m14StkPickList (VoucherNumber, PickListRef, CustCode, CustName, SourceDoc, " _
                   & "DeliveryAddress1, DeliveryAddress2, DeliveryAddress3, EntryStaff, EntryDate, Location, " _
                   & "SourceDocDate, ReadyStatus, InCharge) " _
                   & "VALUES ('" & cls00Regional.String_Filter(pVoucherNumber) & "', " _
                   & "'" & cls00Regional.String_Filter(pPickListRef) & "', " _
                   & "'" & cls00Regional.String_Filter(pCustId) & "', " _
                   & "'" & cls00Regional.String_Filter(pCustName) & "', " _
                   & "'" & pSourceDoc & "', " _
                   & "'" & cls00Regional.String_Filter(pDeliveryAddress1) & "', " _
                   & "'" & cls00Regional.String_Filter(pDeliveryAddress2) & "', " _
                   & "'" & cls00Regional.String_Filter(pDeliveryAddress3) & "', " _
                   & "'" & pStaffId & "', CONVERT(DATETIME, '" & Now & "', 103), " _
                   & "'" & cls00Regional.String_Filter(pLocation) & "' " _
                   & "CONVERT(DATETIME, '" & pSourceDocDate & "',103), " _
                   & "'" & pReadyStatus & "', '" & pInCharge & "' " _
                   & ") "
            cls00Connection.UpdateData(strSql, vpConnStr)
        Catch ex As Exception
            MsgBox("<z14Stock.m14StkPickList_Insert> " & ex.Message)
            m14StkPickList_Insert = False
        End Try
    End Function

    Public Function m14StkPickListDet_Insert(ByVal pStrSql As String) As Boolean
        m14StkPickListDet_Insert = True

        Dim strSql As String = ""

        Try
            ' Insert data into m14StkPickListDet table based on the parameter SQL passed 
            strSql = "INSERT INTO m14StkPickListDet (VoucherNumber, PickListRef, StockId, Barcode, PartNo, Descrip1, " _
                   & "OrdQty, PickedQty) " _
                   & pStrSql
            cls00Connection.UpdateData(strSql, vpConnStr)
        Catch ex As Exception
            MsgBox("<z14Stock.m14StkPickListDet_Insert> " & ex.Message)
            m14StkPickListDet_Insert = False
        End Try
    End Function
    ' Check the No of Items to match m14StkPickListDet table with the source table (SlsInv/SlsOrder)
    Public Function m14StkPickListDet_CheckItems(ByVal pSourceDoc As String, ByVal pVoucherNumber As String) As Boolean
        m14StkPickListDet_CheckItems = True

        Dim strSql As String = "", ds14StkPickListDet As DataSet = Nothing, ds02Sales As DataSet = Nothing

        Try
            strSql = "SELECT COUNT(*) AS Count, SUM(OrdQty) AS OrdQty FROM m14StkPickListDet WHERE VoucherNumber = '" & pVoucherNumber & "' "
            ds14StkPickListDet = cls00Connection.getDataSet(strSql, vpConnStr)

            If pSourceDoc = "ARIN" Then
                strSql = "SELECT COUNT(*) AS Count, SUM(Quantity) AS OrdQty FROM m02SalesDet WHERE VoucherNumber = '" & pVoucherNumber & "' "
                ds02Sales = cls00Connection.getDataSet(strSql, vpConnStr)
            ElseIf pSourceDoc = "SORD" Then
                strSql = "SELECT COUNT(*) AS Count, SUM(QuantityOrder) AS OrdQty FROM m02SoDet WHERE SoNumber = '" & pVoucherNumber & "' "
                ds02Sales = cls00Connection.getDataSet(strSql, vpConnStr)
            End If

            If Val(ds14StkPickListDet.Tables(0).Rows(0)!Count.ToString) <> Val(ds02Sales.Tables(0).Rows(0)!Count.ToString) _
              Or Val(ds14StkPickListDet.Tables(0).Rows(0)!OrdQty.ToString) <> Val(ds02Sales.Tables(0).Rows(0)!OrdQty.ToString) Then
                m14StkPickListDet_CheckItems = False
            End If

        Catch ex As Exception
            MsgBox("<z14Stock.m14StkPickListDet_CheckItems> " & ex.Message)
            m14StkPickListDet_CheckItems = False
        End Try
    End Function
#End Region

#Region "STOCK CHECK OUT"
    Public Function m14StkCheckOut_Insert(ByVal pVoucherNumber, ByVal pLoadingNumber, ByVal pPickListRef,
    ByVal pCustId, ByVal pCustName, ByVal pSourceDoc, ByVal pDeliveryAddress1, ByVal pDeliveryAddress2,
    ByVal pDeliveryAddress3, ByVal pStaffId, ByVal pVehicleNo, ByVal pBeginMileage, ByVal pDelStaffId, ByVal pLocation) As Boolean
        m14StkCheckOut_Insert = True

        Dim strSql As String = ""
        Try
            strSql = "INSERT INTO m14StkCheckOut (VoucherNumber, LoadingNumber, PickListRef, CustCode, CustName, SourceDoc, " _
                   & "DeliveryAddress1, DeliveryAddress2, DeliveryAddress3, EntryStaff, EntryDate, " _
                   & "VehicleNo, BeginMileage, DelStaffId, Status, Location) " _
                   & "VALUES ('" & cls00Regional.String_Filter(pVoucherNumber) & "', " _
                   & "'" & cls00Regional.String_Filter(pLoadingNumber) & "', " _
                   & "'" & cls00Regional.String_Filter(pPickListRef) & "', " _
                   & "'" & cls00Regional.String_Filter(pCustId) & "', " _
                   & "'" & cls00Regional.String_Filter(pCustName) & "', " _
                   & "'" & pSourceDoc & "', " _
                   & "'" & cls00Regional.String_Filter(pDeliveryAddress1) & "', " _
                   & "'" & cls00Regional.String_Filter(pDeliveryAddress2) & "', " _
                   & "'" & cls00Regional.String_Filter(pDeliveryAddress3) & "', " _
                   & "'" & pStaffId & "', CONVERT(DATETIME, '" & Now & "', 103), " _
                   & "'" & cls00Regional.String_Filter(pVehicleNo) & "', " _
                   & "'" & cls00Regional.String_Filter(pBeginMileage) & "', " _
                   & "'" & cls00Regional.String_Filter(UCase(pDelStaffId)) & "', 'O', " _
                   & "'" & cls00Regional.String_Filter(pLocation) & "' " _
                   & ") "
            cls00Connection.UpdateData(strSql, vpConnStr)
        Catch ex As Exception
            MsgBox("<z14Stock.m14StkCheckOut_Insert> " & ex.Message)
            m14StkCheckOut_Insert = False
        End Try
    End Function

    Public Function m14StkCheckOutDet_Insert(ByVal pStrSql) As Boolean
        m14StkCheckOutDet_Insert = True

        Dim strSql As String = ""
        Try
            strSql = "INSERT INTO m14StkCheckOutDet (VoucherNumber, LoadingNumber, StockId, Barcode, " _
                   & "PartNo, Descrip1, OrdQty, DelQty) " _
                   & pStrSql
            cls00Connection.UpdateData(strSql, vpConnStr)
        Catch ex As Exception
            MsgBox("<z14Stock.m14StkCheckOutDet_Insert> " & ex.Message)
            m14StkCheckOutDet_Insert = False
        End Try
    End Function

    Public Function m14StkCheckOutDet_CheckItems(ByVal pSourceDoc, ByVal pVoucherNumber) As Boolean
        m14StkCheckOutDet_CheckItems = True

        Dim strSql As String = "", ds14StkCheckOutDet As DataSet = Nothing, ds02Sales As DataSet = Nothing
        Try
            strSql = "SELECT COUNT(*) AS Count, SUM(OrdQty) AS OrdQty FROM m14StkCheckOutDet WHERE VoucherNumber = '" & pVoucherNumber & "' "
            ds14StkCheckOutDet = cls00Connection.getDataSet(strSql, vpConnStr)

            If pSourceDoc = "ARIN" Then
                strSql = "SELECT COUNT(*) AS Count, SUM(Quantity) AS OrdQty FROM m02SalesDet WHERE VoucherNumber = '" & pVoucherNumber & "' "
                ds02Sales = cls00Connection.getDataSet(strSql, vpConnStr)
            ElseIf pSourceDoc = "SORD" Then
                strSql = "SELECT COUNT(*) AS Count, SUM(QuantityOrder) AS OrdQty FROM m02SoDet WHERE SoNumber = '" & pVoucherNumber & "' "
                ds02Sales = cls00Connection.getDataSet(strSql, vpConnStr)
            End If

            If Val(ds14StkCheckOutDet.Tables(0).Rows(0)!Count.ToString) <> Val(ds02Sales.Tables(0).Rows(0)!Count.ToString) _
              Or Val(ds14StkCheckOutDet.Tables(0).Rows(0)!OrdQty.ToString) <> Val(ds02Sales.Tables(0).Rows(0)!OrdQty.ToString) Then
                m14StkCheckOutDet_CheckItems = False
            End If
        Catch ex As Exception
            MsgBox("<z14Stock.m14StkCheckOutDet_CheckItems> " & ex.Message)
            m14StkCheckOutDet_CheckItems = False
        End Try
    End Function
#End Region

#Region "DELIVERY ORDER"
    Public Function m02Do_Exist(ByVal pVoucherNumber As String) As Boolean
        m02Do_Exist = False

        Dim strSql As String = "", ds02Do As DataSet = Nothing
        Try
            strSql = "SELECT VoucherNumber FROM m02Do " _
                    & "WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' "
            ds02Do = cls00Connection.getDataSet(strSql, vpConnStr)

            If ds02Do.Tables(0).Rows.Count > 0 Then
                m02Do_Exist = True
            End If
        Catch ex As Exception
            MsgBox("<z14Stock.m02Do_Exist> " & ex.Message)
        End Try
    End Function
#End Region

#Region "BRAND"
    Public Function InitSqlCodeBrand(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCodeBrand = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",Brand) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ','" & Strings.Left(strSysPrefix, 15) & "')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCodeBrand = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.InitSqlCodeBrand> " & ex.Message)
        End Try
    End Function
#End Region

#Region "GROUP"
    Public Function InitSqlCodeGroup(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCodeGroup = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",StkGroup) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ','" & Strings.Left(strSysPrefix, 15) & "')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCodeGroup = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.InitSqlCodeBrand> " & ex.Message)
        End Try
    End Function

    Public Function InitSqlCodeStkClass(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCodeStkClass = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",StkClass) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ','" & Strings.Left(strSysPrefix, 15) & "')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCodeStkClass = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.InitSqlCodeBrand> " & ex.Message)
        End Try
    End Function
#End Region

#Region "CATEGORY"
    Public Function InitSqlCodeCategory(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCodeCategory = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",Category) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ','')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCodeCategory = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.InitSqlCodeCategory> " & ex.Message)
        End Try
    End Function
#End Region

#Region "BRANCH/WAREHOUSE/LOCATION"
    Public Function InitSqlCodeLocation(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCodeLocation = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",Location) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ','')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCodeLocation = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.InitSqlCodeLocation> " & ex.Message)
        End Try
    End Function
#End Region

#Region "STOCK ONHAND MAX"
    Public Function m14StockOnhandMax_QtyTender(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String) As Double
        m14StockOnhandMax_QtyTender = 0
        Try
            Dim dsTemp As New DataSet

            dsTemp = cls00Connection.getDataSet("SELECT QtyTender FROM m14StockOnhandMax WHERE " &
                "StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                "Location = '" & cls00Regional.String_Filter(pLocation) & "' AND " &
                "StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' ORDER BY Code DESC ")

            If RowCount(dsTemp) > 0 Then
                m14StockOnhandMax_QtyTender = Val(GetDsValue(dsTemp, "QtyTender"))
            Else
                m14StockOnhandMax_QtyTender = 0
            End If

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14StockOnhandMax_QtyTender> " & ex.Message)
        End Try
    End Function
    Public Function m14StockOnhandMax_QtyConstruct(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String) As Double
        m14StockOnhandMax_QtyConstruct = 0
        Try
            Dim dsTemp As New DataSet

            dsTemp = cls00Connection.getDataSet("SELECT QtyConstruct FROM m14StockOnhandMax WHERE " &
                "StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                "Location = '" & cls00Regional.String_Filter(pLocation) & "' AND " &
                "StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' ORDER BY Code DESC ")

            If RowCount(dsTemp) > 0 Then
                m14StockOnhandMax_QtyConstruct = Val(GetDsValue(dsTemp, "QtyConstruct"))
            Else
                m14StockOnhandMax_QtyConstruct = 0
            End If

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14StockOnhandMax_QtyConstruct> " & ex.Message)
        End Try
    End Function
    Public Function m14StockOnhandMax_PromptPct(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String) As Double
        m14StockOnhandMax_PromptPct = 0
        Try
            Dim dsTemp As New DataSet

            dsTemp = cls00Connection.getDataSet("SELECT PromptPct FROM m14StockOnhandMax WHERE " &
                "StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                "Location = '" & cls00Regional.String_Filter(pLocation) & "' AND " &
                "StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' ORDER BY Code DESC ")

            If RowCount(dsTemp) > 0 Then
                m14StockOnhandMax_PromptPct = Val(GetDsValue(dsTemp, "PromptPct"))
            Else
                m14StockOnhandMax_PromptPct = 0
            End If

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14StockOnhandMax_PromptPct> " & ex.Message)
        End Try
    End Function
    Public Function m14StockOnhandMax_chkGroup(ByVal pStockID As String, ByVal pLocation As String, ByVal pStkLoca As String) As Integer
        m14StockOnhandMax_chkGroup = 0
        Try
            Dim dsTemp As New DataSet

            dsTemp = cls00Connection.getDataSet("SELECT chkGroup FROM m14StockOnhandMax WHERE " &
                "StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                "Location = '" & cls00Regional.String_Filter(pLocation) & "' AND " &
                "StkLoca = '" & cls00Regional.String_Filter(pStkLoca) & "' ORDER BY Code DESC ")

            If RowCount(dsTemp) > 0 Then
                m14StockOnhandMax_chkGroup = Math.Abs(Val(GetDsValue(dsTemp, "chkGroup")))
            Else
                m14StockOnhandMax_chkGroup = 0
            End If

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14StockOnhandMax_chkGroup> " & ex.Message)
        End Try
    End Function
#End Region

#Region "GRN"
    Public Sub m14GRN_Recal_ACM(ByRef pCode As String)
        Dim dsTemp As New DataSet
        dsTemp = cls00Connection.getDataSet("SELECT * FROM m14GRN WHERE Code=" & pCode)
        If RowCount(dsTemp) <= 0 Then dsTemp.Clear() : dsTemp.Dispose() : Exit Sub
        Try
            Dim vOAddVal As Double = m14GRN_Recal_ACM(Val(GetDsValue(dsTemp, "OArrivalNotive")), Val(GetDsValue(dsTemp, "OBankAmt")), Val(GetDsValue(dsTemp, "OFreightVal")),
                                                       Val(GetDsValue(dsTemp, "OInsurVal")), Val(GetDsValue(dsTemp, "OOtherVal")), Val(GetDsValue(dsTemp, "OOthVal1Fact")),
                                                       Val(GetDsValue(dsTemp, "ACMpct")), Val(GetDsValue(dsTemp, "oGRValue")))

            cls00Connection.UpdateData("UPDATE m14GRN SET " &
                                       "OAddVal='" & vOAddVal & "' " &
                                       "WHERE Code=" & pCode)

            Call m14GRN_Recal_ACM_Exchange(GetDsValue(dsTemp, "Code"))

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14GRN_Recal_ACM> " & ex.Message)
        End Try
    End Sub

    Public Function m14GRN_Recal_ACM(ByVal pCode As Integer, ByRef pArrivalNotive As Double, ByRef pBankAmt As Double, ByVal pFreightVal As Double, ByVal pInsurVal As Double, ByVal pOtherVal As Double,
                                     ByVal pOthVal1Fact As Double, ByVal pACMpct As Double, ByRef pGRValue As Double) As Double
        m14GRN_Recal_ACM = 0
        Try
            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT * FROM m14GRN WHERE Code=" & pCode)

            If RowCount(dsTemp) <= 0 Then dsTemp.Clear() : dsTemp.Dispose() : Exit Function

            pArrivalNotive = Val(GetDsValue(dsTemp, "OArrivalNotive"))
            pBankAmt = Val(GetDsValue(dsTemp, "OBankAmt"))
            pGRValue = Val(GetDsValue(dsTemp, "oGRValue"))

            m14GRN_Recal_ACM = m14GRN_Recal_ACM(pArrivalNotive, pBankAmt, pFreightVal,
                                                       pInsurVal, pOtherVal, pOthVal1Fact,
                                                       pACMpct, pGRValue)
        Catch ex As Exception
            Throw New Exception(" <z14Stock.m14GRN_Recal_ACM> " & ex.Message)
        End Try
    End Function

    Public Function m14GRN_Recal_ACM(ByVal pArrivalNotive As Double, ByVal pBankAmt As Double, ByVal pFreightVal As Double, ByVal pInsurVal As Double, ByVal pOtherVal As Double, ByVal pOthVal1Fact As Double,
                                     ByVal pACMpct As Double, ByVal pGRValue As Double) As Double
        m14GRN_Recal_ACM = 0
        Try
            m14GRN_Recal_ACM = (pArrivalNotive + pBankAmt + pFreightVal _
            + pInsurVal + pOtherVal _
            + pOthVal1Fact) * (1 + pACMpct / 100) _
            + pGRValue * pACMpct / 100
        Catch ex As Exception
            Throw New Exception(" <z14Stock.m14GRN_Recal_ACM> " & ex.Message)
        End Try
    End Function

    Public Sub m14GRN_Recal_ACM_Exchange(ByRef pCode As String)
        Dim dsTemp As New DataSet
        dsTemp = cls00Connection.getDataSet("SELECT * FROM m14GRN WHERE Code=" & pCode)
        If RowCount(dsTemp) <= 0 Then dsTemp.Clear() : dsTemp.Dispose() : Exit Sub
        Try
            Using dsDet = cls00Connection.getDataSet("Select sum(isnull(ManualAddValue,0)) ManualAddValue from m14GrnDet where GRNote = '" & GetDsValue(dsTemp, "GRNote") & "'")
                If RowCount(dsDet) > 0 Then
                    cls00Connection.UpdateData("UPDATE m14GRN SET " &
                                        "ArrivalNotive='" & cls00Regional.Number_Round(Val(GetDsValue(dsTemp, "OArrivalNotive")) * Val(GetDsValue(dsTemp, "ACMExRate")), 2) & "', " &
                                        "BankAmt='" & cls00Regional.Number_Round(Val(GetDsValue(dsTemp, "OBankAmt")) * Val(GetDsValue(dsTemp, "ACMExRate")), 2) & "', " &
                                        "FreightVal='" & cls00Regional.Number_Round(Val(GetDsValue(dsTemp, "OFreightVal")) * Val(GetDsValue(dsTemp, "ACMExRate")), 2) & "', " &
                                        "InsurVal='" & cls00Regional.Number_Round(Val(GetDsValue(dsTemp, "OInsurVal")) * Val(GetDsValue(dsTemp, "ACMExRate")), 2) & "', " &
                                        "OtherVal='" & cls00Regional.Number_Round(Val(GetDsValue(dsTemp, "OOtherVal")) * Val(GetDsValue(dsTemp, "ACMExRate")), 2) & "', " &
                                        "AddVal=" & cls00Regional.Number_Round(Val(GetDsValue(dsTemp, "OAddVal")) * Val(GetDsValue(dsTemp, "ACMExRate")), 2) & "+" & Format2Value(GetDsValue(dsDet, "ManualAddValue")) & " " &
                                        "WHERE Code=" & pCode)
                End If
            End Using
            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14GRN_Recal_ACM_Exchange> " & ex.Message)
        End Try
    End Sub
    Public Sub m14GRNdet_Recal_ACM(ByRef pCode As String)
        Dim dsTemp As New DataSet
        dsTemp = cls00Connection.getDataSet("SELECT * FROM m14GRN WHERE Code=" & pCode)
        If RowCount(dsTemp) <= 0 Then dsTemp.Clear() : dsTemp.Dispose() : Exit Sub
        Try
            If Val(GetDsValue(dsTemp, "GrValue")) = 0 Then Exit Sub
            Dim grNote = GetDsValue(dsTemp, "GRNote")
            'Update the Additional value by % of the base values
            Dim DetMnlAddVal = Val(GetDsValue(cls00Connection.getDataSet("(select isnull(sum(ManualAddValue),0) AddVal from m14grndet where GRNOTE='" & grNote & "')"), "AddVal"))
            Dim addVal = Val(GetDsValue(dsTemp, "AddVal")) - DetMnlAddVal
            cls00Connection.UpdateData("UPDATE m14GRNdet SET AddVal = Value * " & addVal & "/" & GetDsValue(dsTemp, "GrValue") &
                                        " WHERE GrNote = '" & grNote & "' ")

            'Get the Difference
            Dim dsTempSum As New DataSet, LNdiffVal As Double
            dsTempSum = cls00Connection.getDataSet("SELECT SUM(AddVal) as AddValSum FROM m14GRNdet WHERE GrNote = '" & grNote & "' ")
            If RowCount(dsTempSum) <= 0 Then
                LNdiffVal = 0
            Else
                LNdiffVal = Val(GetDsValue(dsTempSum, "AddValSum"))
            End If
            LNdiffVal = addVal - LNdiffVal
            dsTempSum.Clear()
            dsTempSum.Dispose()

            'Add the Difference to the last item
            Dim dsGRNDet As New DataSet
            dsGRNDet = cls00Connection.getDataSet("SELECT * FROM m14GRNdet WHERE GrNote = '" & grNote & "' " &
                                        " ORDER BY Sequence DESC, StockID DESC ")

            If RowCount(dsGRNDet) > 0 Then
                cls00Connection.UpdateData("UPDATE m14GRNDet SET " &
                                        "AddVal=" & Val(GetDsValue(dsGRNDet, "AddVal")) + Val(LNdiffVal) &
                                        " WHERE Code=" & GetDsValue(dsGRNDet, "Code"))
            End If
            dsGRNDet.Clear()
            dsGRNDet.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14GRNdet_Recal_ACM> " & ex.Message)
        End Try
    End Sub
    Public Function m14GrnDet_Exist(ByVal pGrNote As String, ByVal pStockID As String, ByVal pPoNumber As String, Optional ByVal pPOCode As Double = 0) As Boolean
        m14GrnDet_Exist = False
        Try
            Dim vRsTemp As New DataSet

            With vRsTemp
                vRsTemp = cls00Connection.getDataSet("SELECT * FROM m14GrnDet WHERE " &
                    "GrNote = '" & cls00Regional.String_Filter(pGrNote) & "' AND " &
                    "StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
                    "PoNo = '" & cls00Regional.String_Filter(pPoNumber) & "' " &
                    IIf(pPOCode = 0, "", " AND PoCode = " & pPOCode))

                If RowCount(vRsTemp) = 0 Then
                    m14GrnDet_Exist = False
                Else
                    m14GrnDet_Exist = True
                End If
            End With
        Catch ex As Exception
            MsgBox("<z14Stock.m14GrnDet_Exist> " & ex.Message)
        End Try
    End Function

    Public Function m14GRNDet_Qty(ByVal pGrNote As String, ByVal pStockID As String) As Integer
        m14GRNDet_Qty = 0
        Try
            Dim dsGRNDet As DataSet = cls00Connection.getDataSet("SELECT * FROM m14GRNDet WHERE GrNote = '" & cls00Regional.String_Filter(pGrNote) & "' AND " &
                    "StockID = '" & cls00Regional.String_Filter(pStockID) & "' ")

            If RowCount(dsGRNDet) > 0 Then
                m14GRNDet_Qty = Val(GetDsValue(dsGRNDet, "QtyIN"))
            End If
            dsGRNDet.Clear()
            dsGRNDet.Dispose()

            Exit Function
        Catch ex As Exception
            MsgBox("<z14Stock.m14GRNDet_Qty> " & ex.Message)
        End Try
    End Function
#End Region

#Region "PO"
    Public Sub m14Stock_PO_LastPurPrice(ByVal pRsHeader As DataSet, ByVal pRsDetail As DataSet, ByVal I As Integer)
        Try
            If GetDsValue(pRsDetail, "RefType", I).Trim = "" Then Exit Sub
            Dim dsMQ As New DataSet
            dsMQ = cls00Connection.getDataSet("SELECT code FROM m12MaterialQuote WHERE StockId=N'" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "RefType", I)) & "' and LastPurchasePrice=1 and Status='A' and ( SupplierCode=N'" & cls00Regional.String_Filter(GetDsValue(pRsHeader, "CustCode")) & "' or isnull(SupplierCode,'') ='' )")
            If RowCount(dsMQ) > 0 Then
                If IsDate(GetDsValue(pRsHeader, "PoDate")) Then
                    cls00Connection.UpdateData("update m12MaterialQuote set Status='E',ValidToDate=convert(datetime,'" & CDate(GetDsValue(pRsHeader, "PoDate")).AddDays(-1).ToString("dd/MM/yyyy") & "',103) where code=" & Val(GetDsValue(dsMQ, "code")))
                End If
            End If
            dsMQ.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14Stock_PO_LastPurPrice> " & ex.Message)
        End Try
    End Sub

    Public Sub m14Stock_UpdateLastPurchasePrice(ByVal pSubCode As String, ByVal pStockID As String, ByVal pCustType As String, ByVal pCustCode As String, ByVal pCustName As String, ByVal pDocNumber As String, ByVal pAction As String)
        If vppUpdatePurchasePriceToPriceList = False Then Exit Sub

        Try
            Dim docDate As Date = Now
            Dim Currency As String = ""
            Dim UnitPrice As Decimal = 0, DiscP As Double = 0
            Dim vRefNo As String = "", vModuleX As String = "", vPartNo As String = "", vDescription As String = "", vQuantityOrder As String = ""
            Dim strUnitMs As String = ""

            ' For Update(Reverse) Record, Should Include(Exclude) Itself
            Dim pLinkToken As String = IIf(pAction = "U", "Or", "And")
            Dim pCalToken As String = IIf(pAction = "U", "=", "<>")
            Dim pSubCodeCondition As String = " And B.SubCode='STCK' "

            If vppSplitPurchasePriceBySubCode Then
                pSubCodeCondition = "And B.SubCode=N'" & cls00Regional.String_Filter(pSubCode) & "' "
            Else
                pSubCode = ""
            End If

            Dim dsLastPurchasePrice As DataSet = cls00Connection.getDataSet("select Top 1 A.PoDate, B.* from m02Po A, m02PoDet B where " &
                        "A.PoNumber=B.PoNumber " & pSubCodeCondition & " And B.RefType='" & cls00Regional.String_Filter(pStockID) & "' " &
                        "And (A.PostStatus='P' " & pLinkToken & " A.PoNumber" & pCalToken & "'" & cls00Regional.String_Filter(pDocNumber) & "') " &
                        "And A.ContactType='" & cls00Regional.String_Filter(pCustType) & "' And A.CustCode='" & cls00Regional.String_Filter(pCustCode) & "' " &
                        "And IsNull(B.UnitOriginal, 0)<>0 And IsNull(B.SpecialPrice, 0)<>1 " &
                        IIf(vppUpdatePurchasePriceIncludeMOQ, "", "And IsNull(B.MOQ, 0)<>1 ") &
                        "Order By A.PoDate Desc, B.Code Desc")

            If RowCount(dsLastPurchasePrice) > 0 Then
                If IsDate(GetDsValue(dsLastPurchasePrice, "PoDate")) Then
                    docDate = CDate(GetDsValue(dsLastPurchasePrice, "PoDate"))
                    Currency = GetDsValue(dsLastPurchasePrice, "Currency")
                    UnitPrice = Val(GetDsValue(dsLastPurchasePrice, "UnitOriginal"))
                    vRefNo = GetDsValue(dsLastPurchasePrice, "PoNumber")
                    vPartNo = GetDsValue(dsLastPurchasePrice, "PartNo")
                    vDescription = GetDsValue(dsLastPurchasePrice, "Description")
                    vModuleX = "PURO"
                    strUnitMs = GetDsValue(dsLastPurchasePrice, "UnitMs")
                    DiscP = Format2Value(GetDsValue(dsLastPurchasePrice, "DiscP"))
                    vQuantityOrder = GetDsValue(dsLastPurchasePrice, "QuantityOrder")
                End If
            End If

            Dim dsMQ As New DataSet, sqlCode As Decimal
            dsMQ = cls00Connection.getDataSet("SELECT code FROM m12MaterialQuote WHERE StockId=N'" & cls00Regional.String_Filter(pStockID) & "'" &
                                              IIf(vppSplitPurchasePriceBySubCode, " And SubCode=N'" & cls00Regional.String_Filter(pSubCode) & "'", "") &
                                              " And SupplierCode=N'" & cls00Regional.String_Filter(pCustCode) & "' And LastPurchasePrice=1")
            If RowCount(dsMQ) > 0 Then
                sqlCode = Val(GetDsValue(dsMQ, "code"))
            Else
                sqlCode = cls00Common.InitSqlCode("m12MaterialQuote ", "SupplierCode", "EntryStaff", vpStaffId, vpConnStr)
                cls00Connection.UpdateData("update m12MaterialQuote Set EntryStaff=N'" & cls00Regional.String_Filter(vpStaffId) & "'," &
                                                    "EntryDate=GetDate() where code=" & sqlCode)
            End If

            cls00Connection.UpdateData("update m12MaterialQuote set SupplierType=N'" & cls00Regional.String_Filter(pCustType) & "'," &
                                        "ModuleX=N'" & cls00Regional.String_Filter(vModuleX) & "'," &
                                        "SubCode=N'" & cls00Regional.String_Filter(pSubCode) & "'," &
                                        "RefNo=N'" & cls00Regional.String_Filter(vRefNo) & "'," &
                                        "SupplierCode=N'" & cls00Regional.String_Filter(pCustCode) & "'," &
                                        "SupplierName=N'" & cls00Regional.String_Filter(pCustName) & "'," &
                                        "StockId=N'" & cls00Regional.String_Filter(pStockID) & "'," &
                                        "Currency=N'" & cls00Regional.String_Filter(Currency) & "'," &
                                        "PartNo=N'" & cls00Regional.String_Filter(vPartNo) & "'," &
                                        "UnitMs=N'" & cls00Regional.String_Filter(strUnitMs) & "'," &
                                        "Description=N'" & cls00Regional.String_Filter(Strings.Left(vDescription, 200)) & "'," &
                                        "refqty=" & Val(vQuantityOrder) & "," &
                                        IIf(vppUpdatePurchasePriceClearValidToDate, "ValidToDate=NULL,", "") &
                                        "LastAddEditStaff=N'" & cls00Regional.String_Filter(vpStaffId) & "'," &
                                        "LastAddEditDate=GetDate()," &
                                        "LastPurchasePrice=1," &
                                        "Status='A'," &
                                        "UnitPrice=" & UnitPrice & "," &
                                        "DiscountPct = " & DiscP & "," &
                                        " QuoteDate=convert(datetime,'" & CDate(docDate) & "',103) where code=" & sqlCode)

            Call DBSetNull2Zero("m12MaterialQuote", "Code", sqlCode)
            Call cls00Common.pProcessNullFields("m12MaterialQuote", vpConnStr, "code=" & sqlCode)

            cls00Connection.UpdateData("delete from m12MaterialQuote where UnitPrice<=0")

            dsMQ.Clear()
            dsMQ.Dispose()

            dsLastPurchasePrice.Clear()
            dsLastPurchasePrice.Dispose()

            Call pUpdateRptLstPurchasePrice(pStockID)

        Catch ex As Exception
            MsgBox("<z14Stock.m14Stock_UpdateLastPurchasePrice> " & ex.Message)
        End Try
    End Sub

    Private Sub pUpdateRptLstPurchasePrice(ByVal pStockID As String)
        Dim vUnitPrice As Decimal = 0
        Dim dsTmp As DataSet = cls00Connection.getDataSet("select Top 1 UnitPrice from m12MaterialQuote where StockID=N'" & cls00Regional.String_Filter(pStockID) & "' And IsNull(SpecialPrice, 0)<>1 Order by QuoteDate Desc, Code Desc")
        If RowCount(dsTmp) > 0 Then
            vUnitPrice = Val(GetDsValue(dsTmp, "UnitPrice"))
        End If
        dsTmp.Clear()
        dsTmp.Dispose()

        cls00Connection.UpdateData("update m14Stock set RptLstPurchasePrice=" & vUnitPrice & " where StockID=N'" & cls00Regional.String_Filter(pStockID) & "' ")
    End Sub

    Public Sub m14Stock_UpdateLastSellingPrice(ByVal pSubCode As String, ByVal pStockID As String, ByVal pCustType As String, ByVal pCustCode As String, ByVal pCustName As String, ByVal pDocNumber As String, ByVal pAction As String)
        If vppUpdateSellingPriceToPriceList = False Then Exit Sub
        If vppExcludeInvFromIncoming Then
            Dim strTmp = "Select * from m14StockIncomingDet where SalesInvNo ='" & cls00Regional.String_Filter(pDocNumber) & "' "
            Dim dsTmp = cls00Connection.getDataSet(strTmp)
            If RowCount(dsTmp) > 0 Then
                dsTmp.Dispose()
                Exit Sub
            End If
            dsTmp.Dispose()
        End If
        Try
            Dim docDate As Date = "1900-01-01"
            Dim Currency As String = ""
            Dim UnitPrice As Decimal = 0, vRefQty As Decimal = 0
            Dim vRefNo As String = "", vModuleX As String = "", vPartNo As String = "", vDescription As String = ""
            Dim strUnitMs As String = ""
            Dim Salesman As String = ""

            ' For Update(Reverse) Record, Should Include(Exclude) Itself
            Dim pLinkToken As String = IIf(pAction = "U", "Or", "And")
            Dim pCalToken As String = IIf(pAction = "U", "=", "<>")
            Dim pSubCodeCondition As String = ""

            If vppSplitSellingPriceBySubCode Then
                pSubCodeCondition = "And B.SubCode=N'" & cls00Regional.String_Filter(pSubCode) & "' "
            Else
                pSubCode = ""
            End If

            Dim pDocType As String = ""
            Dim vCombine As Boolean = False
            If vppUpdateSellingPriceARIN = False Then
                pDocType = pDocType & "'ARIN'"
                vCombine = True
            End If
            If vppUpdateSellingPriceARDN = False Then
                If vCombine = True Then
                    pDocType = pDocType & ",'ARDN'"
                Else
                    pDocType = pDocType & "'ARDN'"
                End If
                vCombine = True
            End If
            If vppUpdateSellingPriceARCN = False Then
                If vCombine = True Then
                    pDocType = pDocType & ",'ARCN'"
                Else
                    pDocType = pDocType & "'ARCN'"
                End If
                vCombine = True
            End If
            If pDocType <> "" Then
                pDocType = " AND A.DocType NOT IN (" & pDocType & ") "
            End If

            Dim dsLastSellingPrice As DataSet = cls00Connection.getDataSet("select Top 1 A.SalesDate, A.StaffCode, B.* from m02Sales A, m02SalesDet B where " &
                    "A.VoucherNumber=B.VoucherNumber " & pSubCodeCondition & "And B.RefType='" & cls00Regional.String_Filter(pStockID) & "' " &
                    "And (A.PostStatus='P' " & pLinkToken & " A.VoucherNumber" & pCalToken & "'" & cls00Regional.String_Filter(pDocNumber) & "') " &
                    "And A.ContactType='" & cls00Regional.String_Filter(pCustType) & "' And A.CustCode='" & cls00Regional.String_Filter(pCustCode) & "' " &
                    "And IsNull(B.UnitOriginal, 0)<>0 And IsNull(B.SpecialPrice, 0)<>1 " & IIf(pDocType <> "", pDocType, "") & "" &
                    IIf(vppUpdateSellingPriceIncludeMOQ, "", "And IsNull(B.MOQ, 0)<>1 ") &
                    "Order By A.SalesDate Desc, B.Code Desc")
            If RowCount(dsLastSellingPrice) > 0 Then
                If IsDate(GetDsValue(dsLastSellingPrice, "SalesDate")) Then
                    docDate = CDate(GetDsValue(dsLastSellingPrice, "SalesDate"))
                    Currency = GetDsValue(dsLastSellingPrice, "Currency")
                    UnitPrice = Val(GetDsValue(dsLastSellingPrice, "UnitOriginal"))
                    vRefNo = GetDsValue(dsLastSellingPrice, "VoucherNumber")
                    vPartNo = GetDsValue(dsLastSellingPrice, "MainRefCode")
                    vDescription = GetDsValue(dsLastSellingPrice, "Description")
                    vRefQty = Val(GetDsValue(dsLastSellingPrice, "Quantity"))
                    vModuleX = "ARIN"
                    strUnitMs = GetDsValue(dsLastSellingPrice, "UnitMs")
                    Salesman = GetDsValue(dsLastSellingPrice, "StaffCode")
                End If
            End If

            dsLastSellingPrice.Clear()

            If vppUpdateSellingPriceARSO Then
                Dim sqlStr As String = "select Top 1 A.SoDate, A.InChargeCode, B.* from m02So A, m02SoDet B where " &
                    "A.SoNumber=B.SoNumber " & pSubCodeCondition & " And B.RefType='" & cls00Regional.String_Filter(pStockID) & "' " &
                    "And (A.PostStatus='P' " & pLinkToken & " A.SoNumber" & pCalToken & "'" & cls00Regional.String_Filter(pDocNumber) & "') " &
                    "And A.ContactType='" & cls00Regional.String_Filter(pCustType) & "' And A.CustCode='" & cls00Regional.String_Filter(pCustCode) & "' " &
                    "And IsNull(B.UnitOriginal, 0)<>0 And IsNull(B.SpecialPrice, 0)<>1 " &
                    IIf(vppUpdateSellingPriceIncludeMOQ, "", "And IsNull(B.MOQ, 0)<>1 ") &
                    "Order By A.SoDate Desc, B.Code Desc"
                dsLastSellingPrice = cls00Connection.getDataSet(sqlStr)
                If RowCount(dsLastSellingPrice) > 0 Then
                    If IsDate(GetDsValue(dsLastSellingPrice, "SoDate")) Then
                        If CDate(GetDsValue(dsLastSellingPrice, "SoDate")) > docDate Then
                            docDate = CDate(GetDsValue(dsLastSellingPrice, "SoDate"))
                            Currency = GetDsValue(dsLastSellingPrice, "Currency")
                            UnitPrice = Val(GetDsValue(dsLastSellingPrice, "UnitOriginal"))
                            vRefNo = GetDsValue(dsLastSellingPrice, "SoNumber")
                            vPartNo = GetDsValue(dsLastSellingPrice, "ItemCode")
                            vDescription = GetDsValue(dsLastSellingPrice, "Description")
                            vRefQty = Val(GetDsValue(dsLastSellingPrice, "QuantityOrder"))
                            vModuleX = "ARSO"
                            strUnitMs = GetDsValue(dsLastSellingPrice, "UnitMs")
                            Salesman = GetDsValue(dsLastSellingPrice, "InChargeCode")
                        End If
                    End If
                End If
            End If
            dsLastSellingPrice.Clear()

            If vppUpdateSellingPriceQUOT Then
                dsLastSellingPrice = cls00Connection.getDataSet("select Top 1 A.SoDate, A.InChargeCode, B.* from m02Quote A, m02QuoteDet B where " &
                        "A.SoNumber=B.SoNumber " & pSubCodeCondition & " And B.RefType='" & cls00Regional.String_Filter(pStockID) & "' " &
                        "And (A.PostStatus='P' " & pLinkToken & " A.SoNumber" & pCalToken & "'" & cls00Regional.String_Filter(pDocNumber) & "') " &
                        "And A.ContactType='" & cls00Regional.String_Filter(pCustType) & "' And A.CustCode='" & cls00Regional.String_Filter(pCustCode) & "' " &
                        "And IsNull(B.UnitOriginal, 0)<>0 And IsNull(B.SpecialPrice, 0)<>1 " &
                        IIf(vppUpdateSellingPriceIncludeMOQ, "", "And IsNull(B.MOQ, 0)<>1 ") &
                        "Order By A.SoDate Desc, B.Code Desc")
                If RowCount(dsLastSellingPrice) > 0 Then
                    If IsDate(GetDsValue(dsLastSellingPrice, "SoDate")) Then
                        If CDate(GetDsValue(dsLastSellingPrice, "SoDate")) > docDate Then
                            docDate = CDate(GetDsValue(dsLastSellingPrice, "SoDate"))
                            Currency = GetDsValue(dsLastSellingPrice, "Currency")
                            UnitPrice = Val(GetDsValue(dsLastSellingPrice, "UnitOriginal"))
                            vRefNo = GetDsValue(dsLastSellingPrice, "SoNumber")
                            vPartNo = GetDsValue(dsLastSellingPrice, "ItemCode")
                            vDescription = GetDsValue(dsLastSellingPrice, "Description")
                            vRefQty = Val(GetDsValue(dsLastSellingPrice, "QuantityOrder"))
                            vModuleX = "ARQT"
                            strUnitMs = GetDsValue(dsLastSellingPrice, "UnitMs")
                            Salesman = GetDsValue(dsLastSellingPrice, "InChargeCode")
                        End If
                    End If
                End If
            End If

            Dim dsMQ As New DataSet, sqlCode As Decimal
            dsMQ = cls00Connection.getDataSet("SELECT code FROM m14StockQuote WHERE StockId=N'" & cls00Regional.String_Filter(pStockID) & "' " &
                                              IIf(vppSplitSellingPriceBySubCode, " And SubCode=N'" & cls00Regional.String_Filter(pSubCode) & "' ", "") &
                                              "And SupplierCode=N'" & cls00Regional.String_Filter(pCustCode) & "' And LastSellingPrice=1")
            If RowCount(dsMQ) > 0 Then
                sqlCode = Val(GetDsValue(dsMQ, "code"))
            Else
                sqlCode = cls00Common.InitSqlCode("m14StockQuote ", "SupplierCode", "EntryStaff", vpStaffId, vpConnStr)
                cls00Connection.UpdateData("update m14StockQuote Set EntryStaff=N'" & cls00Regional.String_Filter(vpStaffId) & "'," &
                                            "EntryDate=GetDate() where code=" & sqlCode)
            End If
            Dim str = "update m14StockQuote set SupplierType=N'" & cls00Regional.String_Filter(pCustType) & "'," &
                                            "ModuleX=N'" & cls00Regional.String_Filter(vModuleX) & "'," &
                                            "SubCode=N'" & cls00Regional.String_Filter(pSubCode) & "'," &
                                            "RefNo=N'" & cls00Regional.String_Filter(vRefNo) & "'," &
                                            "SupplierCode=N'" & cls00Regional.String_Filter(pCustCode) & "'," &
                                            "SupplierName=N'" & cls00Regional.String_Filter(pCustName) & "'," &
                                            "StockId=N'" & cls00Regional.String_Filter(pStockID) & "'," &
                                            "Currency=N'" & cls00Regional.String_Filter(Currency) & "'," &
                                            "PartNo=N'" & cls00Regional.String_Filter(vPartNo) & "'," &
                                            "UnitMs=N'" & cls00Regional.String_Filter(strUnitMs) & "'," &
                                            "Salesman=N'" & cls00Regional.String_Filter(Salesman) & "'," &
                                            "Description=N'" & cls00Regional.String_Filter(Strings.Left(vDescription, 200)) & "'," &
                                            IIf(vppUpdateSellingPriceClearValidToDate, "ValidToDate=NULL,", "") &
                                            "LastAddEditStaff=N'" & cls00Regional.String_Filter(vpStaffId) & "'," &
                                            "LastAddEditDate=GetDate()," &
                                            "LastSellingPrice=1," &
                                            "Status='A'," &
                                            "UnitPrice=" & UnitPrice & "," &
                                            "RefQty=" & vRefQty & "," &
                                            "MinimumOrder=0," &
                                            "QuoteDate='" & Format(docDate, "yyyy-MM-dd") & "' where code=" & sqlCode
            cls00Connection.UpdateData(str)

            Call DBSetNull2Zero("m14StockQuote", "Code", sqlCode)
            Call cls00Common.pProcessNullFields("m14StockQuote", vpConnStr, "code=" & sqlCode)

            cls00Connection.UpdateData("delete from m14StockQuote where UnitPrice<=0")

            dsMQ.Clear()
            dsMQ.Dispose()

            dsLastSellingPrice.Clear()
            dsLastSellingPrice.Dispose()

            Call pUpdateRptLstSalesPrice(pStockID)

        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Private Sub pUpdateRptLstSalesPrice(ByVal pStockID As String)
        Try
            Dim vUnitPrice As Decimal = 0
            Dim dsTmp As DataSet = cls00Connection.getDataSet("select Top 1 UnitPrice from m14StockQuote where StockID=N'" & cls00Regional.String_Filter(pStockID) & "' And IsNull(SpecialPrice, 0)<>1 Order by QuoteDate Desc, Code Desc")
            If RowCount(dsTmp) > 0 Then
                vUnitPrice = Val(GetDsValue(dsTmp, "UnitPrice"))
            End If
            dsTmp.Clear()
            dsTmp.Dispose()

            cls00Connection.UpdateData("update m14Stock set RptLstSalesPrice=" & vUnitPrice & " where StockID=N'" & cls00Regional.String_Filter(pStockID) & "' ")
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    ''finish Function for PO Update
    Public Sub m14Stock_PO(ByVal pRsHeader As DataSet, ByVal pRsDetail As DataSet, ByVal I As Integer, ByVal pAction As String)
        Try
            Dim vSql As String, pValue As Double, pStockID As String

            'Get the Stock ID and Order Qty
            With pRsDetail
                pStockID = GetDsValue(pRsDetail, "RefType", I)
                pValue = Val(GetDsValue(pRsDetail, "QuantityOrder", I))
                If pAction = "R" Then pValue = -pValue
            End With

            'Display the information
            Dim f00Prompt As New f00Prompt
            With f00Prompt
                .Enabled = False
                .btnYes.Visible = False
                .btnNo.Visible = False
                .ShowInTaskbar = False
                .Show()
            End With
            If pAction = "U" Then
                f00Prompt.Text = "Updating"
            Else
                f00Prompt.Text = "Reversing"
            End If
            f00Prompt.lblDesc.Text = "P.O.No : " & GetDsValue(pRsHeader, "PoNumber") & vbCrLf & vbCrLf & "Stock ID : " & pStockID & vbCrLf & vbCrLf & "Item No : " & I + 1 & " of " & Val(RowCount(pRsDetail))
            f00Prompt.Refresh()

            vSql = "UPDATE m14Stock Set PlOrder = isnull(PlOrder,0) - " & pValue & " WHERE " &
                    "StockID = '" & cls00Regional.String_Filter(pStockID) & "' and isnull(PlOrder,0) <> 0 "
            cls00Connection.UpdateData(vSql)

            'Recalculate ON ORDER
            Call m14Stock_OnOrder_Recal(pStockID)

            'Create new stock wh/branch if the parameter is set
            If vppPuroCreateLocation = "Y" And pAction = "U" Then
                Call m14StockLocation_OnHand(pStockID,
                                           GetDsValue(pRsDetail, "CostCode", I),
                                            GetDsValue(pRsDetail, "ItemCode", I),
                                            0, 0, New DataSet, False, , , GetDsValue(pRsHeader, "PODATE"))
            End If

            'Update Stock Master's PO, PO date, ...
            If pAction = "U" Then
                vSql = "UPDATE m14Stock SET LSTPPO = '" & GetDsValue(pRsHeader, "PoNumber") & "', " &
                        "LSTPODT = CONVERT(DATETIME, '" & CDate(GetDsValue(pRsHeader, "PODATE")) & "',103), " &
                        "LSTPOCURR = '" & GetDsValue(pRsDetail, "Currency", I) & "', " &
                        "LSTPOCST = " & Val(GetDsValue(pRsDetail, "UnitOriginal", I)) &
                        " WHERE StockID = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "RefType", I)) & "'"
                cls00Connection.UpdateData(vSql)
            End If

            f00Prompt.Close()
            f00Prompt.Dispose()

        Catch ex As Exception
            MsgBox("<z14Stock.m14Stock_PO> " & ex.Message)
        End Try
    End Sub
#End Region

#Region "SO"
    Public Sub m14Stock_SO(ByVal pDsHeader As DataSet, ByVal pDsDetail As DataSet, ByVal pAction As String, ByVal A As Integer)
        Try
            m14Stock_SO(pDsHeader, pDsDetail, pAction, A, True)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub m14Stock_SO(ByVal pDsHeader As DataSet, ByVal pDsDetail As DataSet, ByVal pAction As String, ByVal A As Integer, ByVal pPrompt As Boolean)
        Try
            Dim pStockID As String

            'Get the Stock ID and Order Qty
            With pDsDetail
                pStockID = GetDsValue(pDsDetail, "RefType", A)
            End With

            If pPrompt Then
                'Display the information
                Dim f00Prompt As New f00Prompt
                With f00Prompt
                    .btnYes.Visible = False
                    .btnNo.Visible = False
                    If pAction = "U" Then
                        .Text = "Updating"
                    Else
                        .Text = "Reversing"
                    End If
                    .lblDesc.Text = GetDsValue(pDsHeader, "SoNumber") & vbCrLf & vbCrLf & pStockID
                    .Show()
                    .Enabled = False
                    .Close()
                    .Dispose()
                End With
            End If

            Call m14Stock_BkOrder_Recal(pStockID)
            Call cls02So.PostSoToPickList(pDsHeader, pDsDetail, pAction, A)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
#End Region

#Region "SALES"

    Private Sub updateARINDetailCostValueFromStockMaster(ByVal stockID As String, ByVal quantity As Decimal, ByVal salesDetCode As Decimal, ByVal salesDate As String, ByVal manualSlsCost As String)
        Dim poCost As Decimal = m14Stock_POSCost(stockID)
        If manualSlsCost.Equals("Y") Then
            cls00Connection.UpdateData("UPDATE m02SalesDet SET CostValue=AvgCost*" & quantity & ", 
                                                               EstUnitCost=" & poCost & ", 
                                                               EstCostValue=" & poCost * quantity & " 
                                                               WHERE CODE=" & salesDetCode)
        Else
            Dim avgCost As Decimal = m14Stock_AvgCostForSales(stockID, salesDate)
            cls00Connection.UpdateData("UPDATE m02SalesDet SET AvgCost=" & avgCost & ", 
                                                               CostValue=" & avgCost * quantity & ", 
                                                               EstUnitCost=" & poCost & ", 
                                                               EstCostValue=" & poCost * quantity & " 
                                                               WHERE CODE=" & salesDetCode)
        End If
    End Sub

    'finish
    Public Sub m14Stock_ARIN(ByVal pRsHeader As DataSet, ByVal pRsDetail As DataSet, ByVal I As Integer, ByVal pAction As String)
        Try
            Dim vSql As String, vRsTemp As New DataSet, LNtrid As Double
            With pRsDetail
                Dim dsWHLoca As DataSet = cls00Connection.getDataSet("select * from m02SalesDetWhLoca where RefSQLID=" & GetDsValue(pRsDetail, "code", I))
                If pAction = "U" Then

                    Call updateARINDetailCostValueFromStockMaster(GetDsValue(pRsDetail, "RefType", I), Val(GetDsValue(pRsDetail, "Quantity", I)), Val(GetDsValue(pRsDetail, "CODE", I)), GetDsValue(pRsHeader, "SalesDate"), GetDsValue(pRsDetail, "ManualSlsCost", I))

                    Dim vDocRef As String
                    vDocRef = cls00DocControl.DocControl_Add("STRN", 4, Format(Now, "yyyyMM"))
                    'Reduce OnHand and CostValue

                    Dim LCostValue As Double = 0, LQuantity As Double = 0
                    LCostValue = Val(cls00Common.pGetFiledValue("m02SalesDet", "CostValue", "Code", Val(GetDsValue(pRsDetail, "CODE", I)), vpConnStr))
                    LQuantity = Val(GetDsValue(pRsDetail, "Quantity", I))

                    ' half time
                    If m14Stock_IsKitting(GetDsValue(pRsDetail, "RefType", I)) = False Then
                        Dim LNavgCost As Decimal = Val(cls00Common.pGetFiledValue("m02SalesDet", "AvgCost", "Code", Val(GetDsValue(pRsDetail, "CODE", I)), vpConnStr))
                        If vppAutoDeductStock Then
                            If RowCount(dsWHLoca) > 0 Then
                                For j = 0 To RowCount(dsWHLoca) - 1
                                    Call m14StockLocation_OnHand(GetDsValue(dsWHLoca, "StockID", j), GetDsValue(dsWHLoca, "Location", j), GetDsValue(dsWHLoca, "StkLoca", j),
                                                                 -Val(GetDsValue(dsWHLoca, "CostValue", j)), -Val(GetDsValue(dsWHLoca, "QtyWHLoca", j)), New DataSet, False, , , GetDsValue(pRsHeader, "SalesDate"))
                                Next
                            End If
                        Else
                            Call m14StockLocation_OnHand(GetDsValue(pRsDetail, "RefType", I), GetDsValue(pRsDetail, "CostCode", I), GetDsValue(pRsDetail, "ItemCode", I),
                                                         -LCostValue, -LQuantity, New DataSet, False, , , GetDsValue(pRsHeader, "SalesDate"))
                        End If

                        'ST0909-12 Get AvgCost & AvgCost_NoACM to store into m14StockTrans by Amend vSql on "Insert Transaction" command below
                        'Dim LNqtyBal As Double, LNavgCost As Double, LNavgCost_NoACM As Double
                        Dim LNqtyBal, LNavgCost_NoACM As Decimal
                        LNqtyBal = m14Stock_Onhand(Trim$(GetDsValue(pRsDetail, "RefType", I)))

                        LNavgCost_NoACM = m14Stock_AvgCost_NoACM(Trim$(GetDsValue(pRsDetail, "RefType", I)))


                        If GetDsValue(pRsHeader, "DocType") = "ARCN" Then
                            LNavgCost_NoACM = LNavgCost
                        End If

                        'Insert Transaction
                        If vppAutoDeductStock Then
                            If RowCount(dsWHLoca) > 0 Then
                                For j = 0 To RowCount(dsWHLoca) - 1

                                    Call cls14StockTrans.m14Stock_AddStockTransaction(GetDsValue(dsWHLoca, "StockID", j), GetDsValue(dsWHLoca, "Location", j), GetDsValue(dsWHLoca, "StkLoca", j),
                                                                      "", GetDsValue(pRsHeader, "SalesDate"), "ARIN", "", GetDsValue(pRsHeader, "ContactType"),
                                                                      GetDsValue(pRsHeader, "CustCode"), GetDsValue(pRsHeader, "CustName"), Val(GetDsValue(dsWHLoca, "QtyWHLoca", j)),
                                                                      0, LNavgCost, LNavgCost * Val(GetDsValue(dsWHLoca, "QtyWHLoca", j)), 0,
                                                                      Val(GetDsValue(dsWHLoca, "ValueBase", j)), Val(GetDsValue(pRsDetail, "UnitOriginal", I)),
                                                                      GetDsValue(pRsHeader, "VoucherNumber"), vDocRef, LNqtyBal, LNavgCost, LNavgCost_NoACM,
                                                                      GetDsValue(pRsDetail, "Currency", I), GetDsValue(pRsHeader, "StaffCode"), Format2Value(GetDsValue(pRsDetail, "exchangerate", I)),
                                                                     Format2Value(GetDsValue(pRsDetail, "ValueOriginal", I)), Format2Value(GetDsValue(pRsDetail, "ValueBase", I)), Format2Value(GetDsValue(pRsDetail, "ValueBase", I)),
                                                                       Format2Value(GetDsValue(pRsDetail, "DiscP", I)), "")
                                Next
                            End If

                        Else
                            Call cls14StockTrans.m14Stock_AddStockTransaction(GetDsValue(pRsDetail, "RefType", I), GetDsValue(pRsDetail, "CostCode", I), GetDsValue(pRsDetail, "ItemCode", I),
                                                              "", GetDsValue(pRsHeader, "SalesDate"), "ARIN", "", GetDsValue(pRsHeader, "ContactType"), GetDsValue(pRsHeader, "CustCode"),
                                                              GetDsValue(pRsHeader, "CustName"), Val(GetDsValue(pRsDetail, "Quantity", I)), 0, LNavgCost,
                                                              LNavgCost * Val(GetDsValue(pRsDetail, "Quantity", I)), 0, Val(GetDsValue(pRsDetail, "ValueBase", I)),
                                                              Val(GetDsValue(pRsDetail, "UnitOriginal", I)), GetDsValue(pRsHeader, "VoucherNumber"), vDocRef,
                                                              LNqtyBal, LNavgCost, LNavgCost_NoACM, GetDsValue(pRsDetail, "Currency", I), GetDsValue(pRsHeader, "StaffCode"), Format2Value(GetDsValue(pRsDetail, "exchangerate", I)),
                                                                        Format2Value(GetDsValue(pRsDetail, "ValueOriginal", I)), Format2Value(GetDsValue(pRsDetail, "ValueBase", I)), Format2Value(GetDsValue(pRsDetail, "UnitBase", I)),
                                                                     Format2Value(GetDsValue(pRsDetail, "DiscP", I)), "")
                        End If

                    Else     'Kitting
                        If vppAutoDeductStock Then
                            If RowCount(dsWHLoca) > 0 Then
                                For j = 0 To RowCount(dsWHLoca) - 1
                                    Call m14StockLocation_OnHand_Kitting(GetDsValue(dsWHLoca, "StockID", j), GetDsValue(dsWHLoca, "Location", j), GetDsValue(dsWHLoca, "StkLoca", j),
                          -Val(GetDsValue(dsWHLoca, "QtyWHLoca", j)), GetDsValue(pRsHeader, "SalesDate"))
                                Next
                            End If
                        Else
                            Call m14StockLocation_OnHand_Kitting(GetDsValue(pRsDetail, "RefType", I), GetDsValue(pRsDetail, "CostCode", I), GetDsValue(pRsDetail, "ItemCode", I),
                         -LQuantity, GetDsValue(pRsHeader, "SalesDate"))
                        End If


                        'Get Total Cost for the ITEM
                        Dim LNtotalCost As Double, LSprice As String, LSvalue As Decimal

                        LNtotalCost = m14Kitting_TotalCost(GetDsValue(pRsDetail, "RefType", I))

                        'Update Sales Info for the Kitting componets
                        If LNtotalCost = 0 Then
                            LSprice = Val(GetDsValue(pRsDetail, "UnitBase", I))
                        Else
                            LSprice = Val(GetDsValue(pRsDetail, "UnitBase", I)) & " * m14Kitting.DeductQty * m14Stock.AvgCost / " & LNtotalCost
                        End If
                        vSql = "UPDATE m14Stock SET LSTINV = '" & GetDsValue(pRsHeader, "VoucherNumber") & "', " &
                                "LSTINVDT = CONVERT(DATETIME, '" & GetDsValue(pRsHeader, "SalesDate") & "',103), " &
                                "LSTSLSCURR = '" & GetDsValue(pRsHeader, "Currency") & "', " &
                                "LSTSLSPR = " & LSprice &
                                " FROM m14Stock,m14Kitting WHERE m14Stock.StockID=m14Kitting.KittingID AND " &
                                " m14Kitting.StockID = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "RefType", I)) & "' "
                        cls00Connection.UpdateData(vSql)


                        'Insert Transaction
                        If vppAutoDeductStock Then
                            If RowCount(dsWHLoca) > 0 Then
                                For j = 0 To RowCount(dsWHLoca) - 1
                                    Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT A.KittingID, A.StockID, A.DeductQty, B.AvgCost FROM 
                                       m14Kitting A, m14Stock B WHERE A.KittingID=B.StockID And 
                                       A.StockID = '" & cls00Regional.String_Filter(GetDsValue(dsWHLoca, "StockID", j)) & "'")

                                    For k = 0 To RowCount(dsTmp) - 1

                                        If LNtotalCost = 0 Then
                                            LSvalue = Val(GetDsValue(pRsDetail, "ValueBase", I))
                                        Else
                                            LSvalue = Val(GetDsValue(pRsDetail, "ValueBase", I)) * Val(GetDsValue(dsTmp, "DeductQty", j)) * Val(GetDsValue(dsTmp, "AvgCost", j)) / LNtotalCost
                                        End If
                                        Call cls14StockTrans.m14Stock_AddStockTransaction(GetDsValue(dsTmp, "KittingID", k), GetDsValue(dsWHLoca, "Location", j), GetDsValue(dsWHLoca, "StkLoca", I),
                                                                          "", GetDsValue(pRsHeader, "SalesDate"), "ARIN", "KIT", GetDsValue(pRsHeader, "ContactType"),
                                                                          GetDsValue(pRsHeader, "CustCode"), GetDsValue(pRsHeader, "CustName"),
                                                                          Val(GetDsValue(dsWHLoca, "QtyWHLoca", j)) * Val(GetDsValue(dsTmp, "DeductQty", k)), 0,
                                                                          Val(GetDsValue(dsTmp, "AvgCost", k)),
                                                                          Val(GetDsValue(dsWHLoca, "QtyWHLoca", j)) * Val(GetDsValue(dsTmp, "DeductQty", k)) * Val(GetDsValue(dsTmp, "AvgCost", k)),
                                                                          0, LSvalue, Val(GetDsValue(pRsDetail, "UnitOriginal", I)), GetDsValue(pRsHeader, "VoucherNumber"),
                                                                          "KIT ID: " & GetDsValue(dsTmp, "StockID", k) & "  Qty: " & Val(GetDsValue(dsWHLoca, "Quantity", I)),
                                                                          Val(m14Stock_Onhand(GetDsValue(dsTmp, "KittingID", k))), Val(m14Stock_AvgCostForSales(GetDsValue(dsTmp, "KittingID", k), GetDsValue(pRsHeader, "SalesDate"))),
                                                                          Val(m14Stock_AvgCost_NoACM(GetDsValue(dsTmp, "KittingID", k))), GetDsValue(pRsDetail, "Currency", I),
                                                                          GetDsValue(pRsHeader, "StaffCode"))
                                    Next

                                    dsTmp.Clear()
                                    dsTmp.Dispose()
                                Next
                            End If
                        Else
                            Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT A.KittingID, A.StockID, A.DeductQty, B.AvgCost FROM " &
                                "m14Kitting A, m14Stock B WHERE A.KittingID=B.StockID AND " &
                                "A.StockID = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "RefType", I)) & "'")

                            For k = 0 To RowCount(dsTmp) - 1

                                If LNtotalCost = 0 Then
                                    LSvalue = Val(GetDsValue(pRsDetail, "ValueBase", I))
                                Else
                                    LSvalue = Val(GetDsValue(pRsDetail, "ValueBase", I)) * Val(GetDsValue(dsTmp, "DeductQty", k)) * Val(GetDsValue(dsTmp, "AvgCost", k)) / LNtotalCost
                                End If
                                Call cls14StockTrans.m14Stock_AddStockTransaction(GetDsValue(dsTmp, "KittingID", k), GetDsValue(pRsDetail, "CostCode", I), GetDsValue(pRsDetail, "ItemCode", I),
                                                                  "", GetDsValue(pRsHeader, "SalesDate"), "ARIN", "KIT", GetDsValue(pRsHeader, "ContactType"),
                                                                  GetDsValue(pRsHeader, "CustCode"), GetDsValue(pRsHeader, "CustName"),
                                                                  Val(GetDsValue(pRsDetail, "Quantity", I)) * Val(GetDsValue(dsTmp, "DeductQty", k)), 0,
                                                                  Val(GetDsValue(dsTmp, "AvgCost", k)),
                                                                  Val(GetDsValue(pRsDetail, "Quantity", I)) * Val(GetDsValue(dsTmp, "DeductQty", k)) * Val(GetDsValue(dsTmp, "AvgCost", k)),
                                                                  0, LSvalue, Val(GetDsValue(pRsDetail, "UnitOriginal", I)), GetDsValue(pRsHeader, "VoucherNumber"),
                                                                  "KIT ID: " & GetDsValue(dsTmp, "StockID", k) & "  Qty: " & Val(GetDsValue(pRsDetail, "Quantity", I)),
                                                                  Val(m14Stock_Onhand(GetDsValue(dsTmp, "KittingID", k))), Val(m14Stock_AvgCostForSales(GetDsValue(dsTmp, "KittingID", k), GetDsValue(pRsHeader, "SalesDate"))),
                                                                  Val(m14Stock_AvgCost_NoACM(GetDsValue(dsTmp, "KittingID", k))), GetDsValue(pRsDetail, "Currency", I),
                                                                  GetDsValue(pRsHeader, "StaffCode"))
                            Next

                            dsTmp.Clear()
                            dsTmp.Dispose()
                        End If

                    End If


                    If cls02Sales.m02SalesDetItem_Exist(GetDsValue(pRsHeader, "VoucherNumber"), GetDsValue(pRsDetail, "RefType", I)) = True Then
                        'Update m02SalesDetItem
                        vRsTemp = New DataSet
                        vRsTemp = cls00Connection.getDataSet("SELECT top 1 code FROM m14StockTrans WHERE DocRef = '" &
                            cls00Regional.String_Filter(vDocRef) & "' ORDER BY code DESC ")
                        If RowCount(vRsTemp) > 0 Then LNtrid = Val(GetDsValue(vRsTemp, "code"))

                        If GetDsValue(pRsDetail, "Quantity", I) > 0 Then

                            'Insert Transaction
                            vSql = "INSERT INTO m14StockItemTrans (IDNo,StockID,TRID,LOCATION,STKLOCA," &
                                "TRDATE,TRTYPE,CTYPE,CCODE,CNAME,QTYOUT,UCOST,TCOST,UPRICE,TPRICE," &
                                "REFER,DOCREF,STAFFID) SELECT  B.IDNo,A.RefType," & LNtrid & ",A.CostCode,A.ItemCode," &
                                "CONVERT(DATETIME,'" & GetDsValue(pRsHeader, "SalesDate") & "', 103),'ARIN'," &
                                "'" & cls00Regional.String_Filter(GetDsValue(pRsHeader, "ContactType") & "") & "', " &
                                "'" & cls00Regional.String_Filter(GetDsValue(pRsHeader, "CustCode") & "") & "', " &
                                "'" & cls00Regional.String_Filter(GetDsValue(pRsHeader, "CustName") & "") & "', " &
                                "1, " & m14Stock_AvgCostForSales(GetDsValue(pRsDetail, "RefType", I), GetDsValue(pRsHeader, "SalesDate")) & "," & m14Stock_AvgCostForSales(GetDsValue(pRsDetail, "RefType", I), GetDsValue(pRsHeader, "SalesDate")) & "," &
                                "A.UnitBase,A.UnitBase,A.VoucherNumber,'" & vDocRef & "','" & cls00Regional.String_Filter(GetDsValue(pRsHeader, "staffid") & "") & "' " &
                                "FROM m02SalesDet A, m02SalesDetItem B WHERE A.VoucherNumber=B.VoucherNumber " &
                                "AND A.RefType=B.StockID AND A.VoucherNumber='" & cls00Regional.String_Filter(GetDsValue(pRsHeader, "VoucherNumber") & "") & "' " &
                                "AND A.RefType = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "RefType", I)) & "' "

                            cls00Connection.UpdateData(vSql)

                            cls00Connection.UpdateData("UPDATE m14StockItem SET Status = 'S', " &
                                "OutSource = 'ARIN', OutRef = '" & cls00Regional.String_Filter(GetDsValue(pRsHeader, "VoucherNumber")) & "', " &
                                "OutPrice = A.UnitBase, OutDate = Convert(DATETIME,'" & GetDsValue(pRsHeader, "SalesDate") & "',103), " &
                                "LastAddEditStaff='" & cls00Regional.String_Filter(vpStaffId) & "', LastAddEditDate=GetDate() " &
                                "FROM m02SalesDet A, m02SalesDetItem B, m14StockItem C WHERE A.VoucherNumber=B.VoucherNumber " &
                                "AND A.RefType=B.StockID AND B.UniqueCode=C.Code " &
                                "AND A.VoucherNumber='" & cls00Regional.String_Filter(GetDsValue(pRsHeader, "VoucherNumber")) & "' " &
                                "AND A.RefType = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "RefType", I)) & "' AND C.Status = 'O' ")

                        ElseIf GetDsValue(pRsDetail, "Quantity", I) < 0 Then

                            'Insert Transaction
                            vSql = "INSERT INTO m14StockItemTrans (IDNo,StockID,TRID,LOCATION,STKLOCA," &
                                "TRDATE,TRTYPE,CTYPE,CCODE,CNAME,QTYIN,UCOST,TCOST,UPRICE,TPRICE," &
                                "REFER,DOCREF,STAFFID) SELECT  B.IDNo,A.RefType," & LNtrid & ",A.CostCode,A.ItemCode," &
                                "CONVERT(DATETIME,'" & GetDsValue(pRsHeader, "SalesDate") & "', 103),'ARIN'," &
                                "'" & cls00Regional.String_Filter(GetDsValue(pRsHeader, "ContactType") & "") & "', " &
                                "'" & cls00Regional.String_Filter(GetDsValue(pRsHeader, "CustCode") & "") & "', " &
                                "'" & cls00Regional.String_Filter(GetDsValue(pRsHeader, "CustName") & "") & "', " &
                                "1, " & m14Stock_AvgCostForSales(GetDsValue(pRsDetail, "RefType", I), GetDsValue(pRsHeader, "SalesDate")) & "," & m14Stock_AvgCostForSales(GetDsValue(pRsDetail, "RefType", I), GetDsValue(pRsHeader, "SalesDate")) & "," &
                                "A.UnitBase,A.UnitBase,A.VoucherNumber,'" & vDocRef & "','" & cls00Regional.String_Filter(GetDsValue(pRsHeader, "staffid") & "") & "' " &
                                "FROM m02SalesDet A, m02SalesDetItem B WHERE A.VoucherNumber=B.VoucherNumber " &
                                "AND A.RefType=B.StockID AND A.VoucherNumber='" & cls00Regional.String_Filter(GetDsValue(pRsHeader, "VoucherNumber") & "") & "' " &
                                "AND A.RefType = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "RefType", I)) & "' "

                            cls00Connection.UpdateData(vSql)

                            cls00Connection.UpdateData("UPDATE m14StockItem SET Status = 'O', " &
                                "OutSource = '', OutRef = '', " &
                                "InSource = 'ARIN', InRef = '" & cls00Regional.String_Filter(GetDsValue(pRsHeader, "VoucherNumber")) & "', " &
                                "OutPrice = 0, OutDate=Null, InDate = Convert(DATETIME,'" & GetDsValue(pRsHeader, "SalesDate") & "',103), " &
                                "LastAddEditStaff='" & cls00Regional.String_Filter(vpStaffId) & "', LastAddEditDate=GetDate() " &
                                "FROM m02SalesDet A, m02SalesDetItem B, m14StockItem C WHERE A.VoucherNumber=B.VoucherNumber " &
                                "AND A.RefType=B.StockID AND B.UniqueCode=C.Code " &
                                "AND A.VoucherNumber='" & cls00Regional.String_Filter(GetDsValue(pRsHeader, "VoucherNumber")) & "' " &
                                "AND A.RefType = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "RefType", I)) & "' AND C.Status = 'S' ")

                        End If
                    End If

                Else 'Reverse
                    'ADD OnHand and CostValue

                    Dim DsR As New DataSet, LCostValue As Double = 0, LQuantity As Double = 0
                    DsR = cls00Connection.getDataSet("select  CostValue,Quantity from m02salesdet where code=" & Val(GetDsValue(pRsDetail, "code", I)) & " ")
                    LCostValue = Val(GetDsValue(DsR, "CostValue"))
                    LQuantity = Val(GetDsValue(DsR, "Quantity"))
                    DsR.Clear() : DsR.Dispose()

                    If m14Stock_IsKitting(GetDsValue(pRsDetail, "RefType", I)) = False Then     'Non - Kitting
                        If vppAutoDeductStock Then
                            If RowCount(dsWHLoca) > 0 Then
                                For j = 0 To RowCount(dsWHLoca) - 1
                                    Call m14StockLocation_OnHand(GetDsValue(dsWHLoca, "StockID", j), GetDsValue(dsWHLoca, "Location", j), GetDsValue(dsWHLoca, "StkLoca", j),
                                                                 Val(GetDsValue(dsWHLoca, "CostValue", j)), Val(GetDsValue(dsWHLoca, "QtyWHLoca", j)), New DataSet, False, , , GetDsValue(pRsHeader, "SalesDate"))
                                Next
                            End If
                        Else
                            Call m14StockLocation_OnHand(GetDsValue(pRsDetail, "RefType", I), GetDsValue(pRsDetail, "CostCode", I), GetDsValue(pRsDetail, "ItemCode", I),
                                                         LCostValue, LQuantity, New DataSet, False, , , GetDsValue(pRsHeader, "SalesDate"))
                        End If

                    Else                                                  'Kitting
                        If vppAutoDeductStock Then
                            If RowCount(dsWHLoca) > 0 Then
                                For j = 0 To RowCount(dsWHLoca) - 1
                                    Call m14StockLocation_OnHand_Kitting(GetDsValue(dsWHLoca, "StockID", j), GetDsValue(dsWHLoca, "Location", j), GetDsValue(dsWHLoca, "StkLoca", j),
                                                                         Val(GetDsValue(dsWHLoca, "QtyWHLoca", j)), GetDsValue(pRsHeader, "SalesDate"))
                                Next
                            End If
                        Else
                            Call m14StockLocation_OnHand_Kitting(GetDsValue(pRsDetail, "RefType", I), GetDsValue(pRsDetail, "CostCode", I), GetDsValue(pRsDetail, "ItemCode", I),
                                                                 LQuantity, GetDsValue(pRsHeader, "SalesDate"))
                        End If
                    End If

                    ''Kiiting
                    If m14Stock_IsKitting(GetDsValue(pRsDetail, "RefType", I)) = False Then
                        cls14StockTrans.m14Stock_DeleteTransaction(GetDsValue(pRsHeader, "VoucherNumber"), GetDsValue(pRsDetail, "RefType", I))

                    Else
                        Using ds = cls00Connection.getDataSet("SELECT A.*,B.KittingID,B.DeductQty FROM m14Stock A,m14Kitting B " &
                            "WHERE A.StockID=B.KittingID AND B.StockID = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "RefType", I)) & "' ")

                            If RowCount(ds) > 0 Then
                                For a = 0 To RowCount(ds) - 1
                                    cls14StockTrans.m14Stock_DeleteTransaction(GetDsValue(pRsHeader, "VoucherNumber"), GetDsValue(ds, "KittingID", a))
                                Next a
                            End If
                        End Using
                    End If


                    If cls02Sales.m02SalesDetItem_Exist(cls00Regional.String_Filter(GetDsValue(pRsHeader, "VoucherNumber")), GetDsValue(pRsDetail, "RefType", I)) = True Then
                        'Reverse m02SalesDetItem
                        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m14StockItemTrans WHERE REFER = '" & cls00Regional.String_Filter(GetDsValue(pRsHeader, "VoucherNumber")) & "' ")

                        vSql = "DELETE FROM m14StockItemTrans Where REFER = '" & cls00Regional.String_Filter(GetDsValue(pRsHeader, "VoucherNumber")) & "' "
                        cls00Connection.UpdateData(vSql)

                        If GetDsValue(pRsDetail, "Quantity", I) > 0 Then
                            cls00Connection.UpdateData("UPDATE m14StockItem SET Status = 'O', " &
                                "OutSource = '', OutRef = '',OutPrice=NULL,OutDate=NULL, " &
                                "LastAddEditStaff='" & cls00Regional.String_Filter(vpStaffId) & "', LastAddEditDate=GetDate() " &
                                "FROM m02SalesDet A, m02SalesDetItem B, m14StockItem C WHERE A.VoucherNumber=B.VoucherNumber " &
                                "AND A.RefType=B.StockID AND B.UniqueCode=C.Code " &
                                "AND A.VoucherNumber='" & cls00Regional.String_Filter(cls00Regional.String_Filter(GetDsValue(pRsHeader, "VoucherNumber"))) & "' " &
                                "AND A.RefType = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "RefType", I)) & "' AND C.Status = 'S' ")
                        Else
                            If RowCount(dsTmp) > 0 Then
                                dsTmp = cls00Connection.getDataSet("SELECT Top 1 * FROM m14StockItemTrans WHERE IDNo='" & cls00Regional.String_Filter(GetDsValue(dsTmp, "IDNo")) & "' " &
                                                                   " And StockID='" & cls00Regional.String_Filter(GetDsValue(dsTmp, "StockID")) & "' Order By Code Desc")

                                If RowCount(dsTmp) > 0 Then
                                    cls00Connection.UpdateData("UPDATE m14StockItem SET Status = 'S', " &
                                        "OutSource = 'ARIN', OutRef = '" & cls00Regional.String_Filter(GetDsValue(dsTmp, "REFER")) & "', " &
                                        "OutPrice = A.UnitBase, OutDate = Convert(DATETIME,'" & GetDsValue(dsTmp, "TRDATE") & "',103), " &
                                        "LastAddEditStaff='" & cls00Regional.String_Filter(vpStaffId) & "', LastAddEditDate=GetDate() " &
                                        "FROM m02SalesDet A, m02SalesDetItem B, m14StockItem C WHERE A.VoucherNumber=B.VoucherNumber " &
                                        "AND A.RefType=B.StockID AND B.UniqueCode=C.Code " &
                                        "AND A.VoucherNumber='" & cls00Regional.String_Filter(GetDsValue(dsTmp, "REFER")) & "' " &
                                        "AND A.RefType = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "RefType", I)) & "' AND C.Status = 'O' ")
                                End If
                            End If

                        End If

                        dsTmp.Clear()
                        dsTmp.Dispose()
                    End If
                End If
                Call pUpdateStockTempInv(GetDsValue(pRsDetail, "code", I))
                dsWHLoca.Dispose()
            End With

        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub m14Stock_UpdateStockInfoByAR(ByVal voucherNumber As String)
        Dim strSql As String = ""

        strSql = "UPDATE A SET A.OpenInvQty=(SELECT SUM(E.Quantity) FROM m02Sales D INNER JOIN m02SalesDet E ON D.VoucherNumber=E.VoucherNumber WHERE D.PostStatus='O' and E.SubCode='STCK' AND E.RefType=A.StockID),
                                      A.LSTINV=C.VoucherNumber, A.LSTINVDT=C.SalesDate, A.LSTSLSCURR=C.Currency, A.LSTSLSPR=B.UnitOriginal
									  FROM m14Stock A INNER JOIN m02SalesDet B ON A.StockID=B.RefType And B.SubCode='STCK' INNER JOIN m02Sales C ON B.VoucherNumber=C.VoucherNumber
                                      WHERE C.VoucherNumber='" & cls00Regional.String_Filter(voucherNumber) & "'"

    End Sub

    Public Sub m14Stock_ARIN_QuickStockUpdate(pVoucherNumber As String)
        Dim dsOldAvgCost As New DataSet
        Try
            Dim strStockIdIn = "select refType from m02salesDet where vouchernumber='" & pVoucherNumber & "'" & pQuickSelStk(pVoucherNumber, "")

            pVoucherNumber = cls00Regional.String_Filter(pVoucherNumber)
            Dim vSql = ""
            dsOldAvgCost = cls00Connection.getDataSet("Select AvgCost,StockID From m14Stock where StockiD in (" & strStockIdIn & ")")

            pInsertUpdateStockOnHand(pVoucherNumber)
            'update stockonhand cost and qty
            vSql = vSql & "Update m14StockOnHand set CostValue = A.BalCost, OnHand=A.BalQty
                            from (select A.RefType StockID,A.CostCode,A.itemCode,
                                B.COSTVALUE-(A.Quantity * case when isnull(C.ManualSlsCost,'')='Y' then (B.CostValue+A.CostValue) else B.CostValue end)/
                                    case when isnull(case when C.ManualSlsCost='Y' then isnull(b.onhand,0)+isnull(A.Quantity,0) else isnull(b.onhand,0) end,0)<=0 then 1 else case when C.ManualSlsCost='Y' then isnull(b.onhand,0)+isnull(A.Quantity,0) else isnull(b.onhand,0) end end BalCost,
                                B.ONHAND - A.Quantity BalQty
                                from m02SalesDet A 
                                left join m14StockOnHand B on A.RefType = B.STOCKID
                                Left join m14Stock C on A.RefType=C.StockID
                                And A.CostCode=B.Location And A.ItemCode=B.StkLoca 
                                where A.SubCode = 'STCK' and A.VoucherNumber = '" & pVoucherNumber & "' " & pQuickSelStk(pVoucherNumber, "A.") & ") A
                                Where m14StockOnHand.StockID=A.StockID And m14StockOnHand.Location=A.CostCode and M14StockOnHand.StkLoca=A.ItemCode "
            cls00Connection.UpdateData(vSql)
            'Recalculate stock qty
            m14StockOnHand_RecalAllQty_QuickUpdate(pVoucherNumber)

            vSql = "UPDATE m14Stock Set OnHand = (Select SUM(isnull(OnHand,0)) from m14StockOnHand " &
                    "WHERE m14StockOnHand.StockID = m14Stock.StockID) WHERE " &
                    "StockID IN (" & strStockIdIn & ") " & vbCrLf & vbCrLf

            vSql = vSql & "UPDATE m14Stock Set CostValue = isnull(OnHand,0) * isnull(AvgCost,0) WHERE " &
                        "StockID in (" & strStockIdIn & ") " & vbCrLf & vbCrLf

            vSql = vSql & "Update m14Stock Set AvgCost= isnull(CostValue,0)/Onhand ,AvgCost_NoACM = isnull(CostValue_NoACM,0)/OnHand Where isnull(Onhand,0) <> 0 and 
                        StockID in (" & strStockIdIn & ") " & vbCrLf & vbCrLf

            'insert stock transaction 
            vSql = vSql & "Insert into m14StockTrans(StockID,Location,StkLoca,Trid,TrDate,TrType,SubTrType,CType,CCode,Cname,QtyOut,QtyIn,UCost,TCost,UPrice,
                    TPrice,OrigUnitPrice,Refer,Docref,QtyBal,UAvgCost,UAvgCost_NoACM,Currency,ExRate,ValueOriginal,ValueBase,UnitBase,DiscP,StaffID)
                    Select B.RefType,B.CostCode,B.itemCode,'',A.SalesDate,'ARIN','',A.ContactType,A.CustCode,A.CustName,B.Quantity,0,B.AvgCost,B.CostValue,0,
                    B.ValueBase,B.UnitOriginal,A.VoucherNumber,A.VoucherNumber+'_'+convert(nvarchar,B.Code,0),C.OnHand,C.AvgCost,C.AvgCost_NoACM,B.Currency,A.StaffCode,0,0,0,0,0
                    From m02sales A Inner join m02salesDet B On A.VoucherNumber=B.VoucherNumber
                    left Join m14Stock C On B.RefType=C.StockID where A.VoucherNumber='" & pVoucherNumber & "' " & pQuickSelStk(pVoucherNumber, "B.") & vbCrLf & vbCrLf

            'Update Lastinvoice for stock
            vSql = vSql & "UPDATE m14Stock SET LSTINV = '" & pVoucherNumber & "', 
                            LSTINVDT = A.SalesDate, 
                            LSTSLSCURR = A.Currency,
                            LSTSLSPR = B.UnitOriginal
                            From m02sales A Inner join m02salesDet B On A.VoucherNumber=B.VoucherNumber 
                            WHERE A.VoucherNumber = '" & pVoucherNumber & "'" & pQuickSelStk(pVoucherNumber, "B.") & " and B.Subcode='STCK' and m14Stock.StockID = B.RefType "
            cls00Connection.UpdateData(vSql)

            pInsertCostTrans(dsOldAvgCost, pVoucherNumber)
        Catch ex As Exception
            Throw ex
        Finally
            dsOldAvgCost.Dispose()
        End Try
    End Sub

    Public Sub m14Stock_ARIN_QuickStockReverse(pVoucherNumber As String)
        Try
            Dim vSql = ""
            pVoucherNumber = cls00Regional.String_Filter(pVoucherNumber)
            Dim strStockIdIn = "select refType from m02salesDet where vouchernumber='" & pVoucherNumber & "'" & pQuickSelStk(pVoucherNumber, "")

            Dim dsOldAvgCost = cls00Connection.getDataSet("Select AvgCost,StockID From m14Stock where StockiD in (" & strStockIdIn & ")")

            pInsertUpdateStockOnHand(pVoucherNumber)
            vSql = vSql & "Update m14StockOnHand set CostValue = A.BalCost, OnHand=A.BalQty
                            from (select A.RefType StockID,A.CostCode,A.itemCode,
                                B.COSTVALUE+(A.Quantity * case when isnull(C.ManualSlsCost,'')='Y' then (B.CostValue+A.CostValue) else B.CostValue end)/
                                    case when isnull(case when C.ManualSlsCost='Y' then isnull(b.onhand,0)+isnull(A.Quantity,0) else isnull(b.onhand,0) end,0)<=0 then 1 else case when C.ManualSlsCost='Y' then isnull(b.onhand,0)+isnull(A.Quantity,0) else isnull(b.onhand,0) end end BalCost,
                                B.ONHAND + A.Quantity BalQty
                                from m02SalesDet A 
                                left join m14StockOnHand B on A.RefType = B.STOCKID
                                And A.CostCode=B.Location And A.ItemCode=B.StkLoca 
                                left join m14stock C on A.reftype=C.STOCKID
                                where A.SubCode = 'STCK' and A.VoucherNumber = '" & pVoucherNumber & "' " & pQuickSelStk(pVoucherNumber, "A.") & ") A
                                Where m14StockOnHand.StockID=A.StockID And m14StockOnHand.Location=A.CostCode and M14StockOnHand.StkLoca=A.ItemCode "
            cls00Connection.UpdateData(vSql)

            m14StockOnHand_RecalAllQty_QuickUpdate(pVoucherNumber)


            Using ds = cls00Connection.getDataSet("Select * from m02SalesDet where VouhcerNumber = '" & pVoucherNumber & "'")
                If RowCount(ds) > 0 Then
                    For i = 0 To RowCount(ds) - 1
                        cls14StockTrans.m14Stock_DeleteTransaction(pVoucherNumber, GetDsValue(ds, "Reftype", i))
                    Next
                    'vSql = "DELETE FROM m14StockTrans Where REFER = '" & pVoucherNumber & "'" & vbCrLf & vbCrLf
                    'cls00Connection.UpdateData(vSql)
                End If
            End Using

            pInsertCostTrans(dsOldAvgCost, pVoucherNumber)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    Private Sub pInsertCostTrans(pdsOld As DataSet, pVoucherNumber As String)
        Dim vSql = ""
        If RowCount(pdsOld) > 0 Then
            For i = 0 To RowCount(pdsOld) - 1
                Dim StockID = GetDsValue(pdsOld, "StockID", i)
                Dim OldAvg = GetDsValue(pdsOld, "AvgCost", i)
                vSql = vSql & "Insert into m14StockCostTrans(DocDate,ModuleX,RefDocNo,StockID,AvgCostOld,AvgCostNew,StaffID,TrDate) 
                        select A.SalesDate,'ARIN',A.VoucherNumber,B.RefType," & OldAvg & ",C.AvgCost,'" & cls00Regional.String_Filter(vpStaffId) & "',GetDate()
                        From m02sales A Inner Join m02salesDet B on A.VoucherNumber=B.VoucherNumber
                        Left Join m14Stock C on B.RefType=C.StockID
                        where A.VoucherNumber='" & pVoucherNumber & "' And B.RefType='" & StockID & "'"
                cls00Connection.UpdateData(vSql)
            Next
        End If
    End Sub

    Private Sub pRecalUnpostInv(pVoucherNumber As String)
        Dim vSql = ""
        vSql = "update m14Stock set OpenInvQty=UnPostInv from (
                                select B.RefType, sum(B.Quantity) as UnPostInv from m02Sales A inner join m02SalesDet B on A.VoucherNumber=B.VoucherNumber 
                                where A.PostStatus='O' and B.SubCode='STCK' And B.VoucherNumber='" & pVoucherNumber & "' Group By B.RefType
                            )A
                            where m14Stock.StockID=A.RefType" & vbCrLf & vbCrLf

        cls00Connection.UpdateData(vSql)
    End Sub

    Private Sub pInsertUpdateStockOnHand(pVoucherNumber As String)
        Dim dsSales = cls00Connection.getDataSet("Select * from m02sales where VoucherNumber='" & pVoucherNumber & "'")
        Dim salesDate = IIf(IsDate(GetDsValue(dsSales, "SalesDate")), GetDsValue(dsSales, "SalesDate"), Format(Today, "dd/MM/yyyy"))
        Dim LSdateDiff As String, LStimeDiff As String  'Add in Init Information, 29/08/2006
        Dim strStaffID = cls00Regional.String_Filter(vpStaffId)

        If Not IsDate(vppZStockDefInit) Then
            LSdateDiff = "GetDate()-1"
            LStimeDiff = "cast(getdate() as time)"
        Else
            LSdateDiff = "CONVERT(DATETIME, '" & vppZStockDefInit & "', 103) "
            LStimeDiff = "00:00:00"
        End If
        Dim vSql = ""
        'check the stock onhand is exist,update/insert accordingly
        vSql = vSql & "with SalesDet as (Select * from m02salesdet where VoucherNumber='" & pVoucherNumber & "' " & pQuickSelStk(pVoucherNumber, "") & ")
                        MERGE m14StockOnHand AS T
                        USING SalesDet AS S
                        ON T.StockID = S.RefType
                        And S.CostCode=T.Location And S.ItemCode=T.StkLoca
                        WHEN MATCHED THEN UPDATE set DateA = CONVERT(DateTime,'" & salesDate & "',103), LastAddEditStaff = '" & strStaffID & "', " & " LastAddEditDate = getDate() 
                        WHEN NOT MATCHED THEN INSERT (Location, StkLoca, StockID, OnHand, CostValue,DateA, QtyDiff, StaffDiff, TimeDiff,
                                                    DateDiff, EntryStaff, EntryDate, LastAddEditStaff, LastAddEditDate) VALUES 
                                                    (S.CostCode, S.ItemCode, S.RefType, 0, 0,CONVERT(DateTime,'" & salesDate & "',103) , 0, 'SYSTEMQUICK', " & LStimeDiff & ",
                                                    " & LSdateDiff & ", '" & strStaffID & "', getdate() , '" & strStaffID & "',  getdate() ) ;"
        cls00Connection.UpdateData(vSql)
    End Sub

    Private Function pQuickSelStk(pVoucherNumber As String, pTableAbbrv As String) As String
        Dim str = " and " & pTableAbbrv & "code not in(Select A.Code from m02salesDet A Left Join m14stock B 
							On A.RefType=B.StockID where A.VoucherNumber='" & pVoucherNumber & "' 
							and (isnull(B.KittingYN,'')='Y' OR isnull(B.UniqueID,'')='Y'))"
        Return str
    End Function

    Public Sub pUpdateStockTempInv(ByVal pCode As Integer)
        Try

            Dim dsDet As New DataSet
            dsDet = cls00Connection.getDataSet("select RefType, Quantity from m14SalesDet where code=" & pCode)
            If RowCount(dsDet) <= 0 Then
                dsDet.Dispose()
                Exit Sub
            End If
            Dim dsStock As New DataSet
            dsStock = cls00Connection.getDataSet("select 1 from m14Stock where StockID='" & cls00Regional.String_Filter(GetDsValue(dsDet, "RefType")) & "'")
            If RowCount(dsStock) <= 0 Then
                dsDet.Dispose()
                dsStock.Dispose()
            End If
            Dim tempInv As Decimal = 0
            dsStock = cls00Connection.getDataSet("select sum(B.Quantity) as TempInv from m14Sales A inner join m14SalesDet B on A.VoucherNumber=B.VoucherNumber where A.PostStatus='O' and B.SubCode='STCK'  and B.RefType='" & cls00Regional.String_Filter(GetDsValue(dsDet, "RefType")) & "'")
            tempInv = Val(GetDsValue(dsStock, "TempInv"))
            cls00Connection.UpdateData("update m14Stock set TempInvQty=" & tempInv & " where StockID='" & cls00Regional.String_Filter(GetDsValue(dsDet, "RefType")) & "'")
            dsDet.Dispose()
            dsStock.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    'details default part no
    Public Function m14DefContactPartNo(ByVal stockid As String, ByVal contactid As String) As String
        m14DefContactPartNo = ""
        Dim ds As New DataSet
        ds = cls00Connection.getDataSet("select * from m14VendPartNo where stockid='" & cls00Regional.String_Filter(stockid) & "' and isnull(vendid,'') in ('','" & cls00Regional.String_Filter(contactid) & "') order by vendid,partno")
        If RowCount(ds) > 0 Then
            m14DefContactPartNo = GetDsValue(ds, "partno")
        End If
        ds.Clear()
        ds.Dispose()
    End Function

    Public Function m14StockItem_OpenExist(ByVal pStockID As String, ByVal pIDNo As String) As Boolean

        Dim vDsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m14StockItem WHERE " &
            "Status = 'O' AND StockID = '" & cls00Regional.String_Filter(pStockID) & "' AND " &
            "IDNo = '" & cls00Regional.String_Filter(pIDNo) & "' ")

        If RowCount(vDsTmp) > 0 Then
            m14StockItem_OpenExist = True
        Else
            m14StockItem_OpenExist = False
        End If

        vDsTmp.Clear()
        vDsTmp.Dispose()

    End Function
#End Region

#Region "Payable"
    'finish
    Public Sub m14GRN_AP_Update(ByVal pGrNote As String, ByVal pVoucherNumber As String, ByVal pBillValue As Double, ByVal pBillTotal As Double, ByVal pAction As String,
                                ByVal pVendInv As String, ByVal pVendInvDate As String)
        Select Case pAction
            Case "U"
                cls00Connection.UpdateData("UPDATE m14Grn SET BillValue = 0 WHERE BillValue IS NULL AND GrNote = '" &
                    cls00Regional.String_Filter(pGrNote) & "' ")
                cls00Connection.UpdateData("UPDATE m14Grn SET BillTotal = 0 WHERE BillTotal IS NULL AND GrNote = '" &
                    cls00Regional.String_Filter(pGrNote) & "' ")

                cls00Connection.UpdateData("UPDATE m14Grn SET BillValue = BillValue + " & pBillValue & " " &
                    "WHERE GrNote = '" & cls00Regional.String_Filter(pGrNote) & " ' ")
                cls00Connection.UpdateData("UPDATE m14Grn SET BillTotal = BillTotal + " & pBillTotal & " " &
                    "WHERE GrNote = '" & cls00Regional.String_Filter(pGrNote) & "' ")

                cls00Connection.UpdateData("UPDATE m14Grn SET BillStatus = 'B' WHERE BillValue = oGrValue AND " &
                    "GrNote = '" & cls00Regional.String_Filter(pGrNote) & "' ")
                If Not vppCustomizeCompany = "CHH" Then
                    cls00Connection.UpdateData(" update m14grn set VendInv='" & pVendInv & "', " &
                           " VendDate=" & IIf(IsDate(pVendInvDate), "CONVERT(DATETIME, '" & pVendInvDate & "', 103)", "NULL") & " " &
                           " where GrNote = '" & cls00Regional.String_Filter(pGrNote) & "' ")
                End If

            Case "R"
                cls00Connection.UpdateData("UPDATE m14Grn SET BillValue = 0 WHERE BillValue IS NULL AND GrNote = '" &
                    cls00Regional.String_Filter(pGrNote) & "' ")
                cls00Connection.UpdateData("UPDATE m14Grn SET BillTotal = 0 WHERE BillTotal IS NULL AND GrNote = '" &
                   cls00Regional.String_Filter(pGrNote) & "' ")

                cls00Connection.UpdateData("UPDATE m14Grn SET BillValue = BillValue - " & pBillValue & " " &
                    "WHERE GrNote = '" & cls00Regional.String_Filter(pGrNote) & " ' ")
                cls00Connection.UpdateData("UPDATE m14Grn SET BillTotal = BillTotal - " & pBillTotal & " " &
                    "WHERE GrNote = '" & cls00Regional.String_Filter(pGrNote) & "' ")

                cls00Connection.UpdateData("UPDATE m14Grn SET BillStatus = '' WHERE BillValue < oGrValue AND " &
                    "GrNote = '" & cls00Regional.String_Filter(pGrNote) & "' ")

                If Not vppCustomizeCompany = "CHH" Then
                    cls00Connection.UpdateData(" update m14grn set VendInv='', " &
                               " VendDate=null " &
                               " where GrNote = '" & cls00Regional.String_Filter(pGrNote) & "' ")
                End If
        End Select
    End Sub

    Public Sub m14Stock_APIN(ByVal pRsHeader As DataRow, ByVal pRsDetail As DataRow, ByVal pAction As String)

        Dim vSql As String

        With pRsDetail
            If pAction = "U" Then
                If !SubType & "" <> "" Then
                    'Reduce On Order
                    Call m14Stock_OnOrder(!RefType & "", -Val(!Quantity & ""))
                End If

                vSql = "UPDATE m14Stock SET LSTVIINV = '" & pRsHeader!VoucherNumber & "', " &
                        "LSTVIDT = CONVERT(DATETIME, '" & pRsHeader!Salesdate & "',103), " &
                        "LSTVICURR = '" & pRsHeader!Currency & "', " &
                        "LSTVICST = " & Math.Round(Val(!UnitBase & "") * Val(1 - Val(!DiscP & "") / 100), 2) &
                        " WHERE StockID = '" & cls00Regional.String_Filter(!RefType & "") & "'"
                cls00Connection.UpdateData(vSql)

                '[/ANDREW] 040909 1612 ST0909-12 Get AvgCost & AvgCost_NoACM to store into m14StockTrans by Amend vSql on "Insert Transaction" command below
                Dim LNqtyBal As Double, LNavgCost As Double, LNavgCost_NoACM As Double

                LNqtyBal = m14Stock_Onhand(Trim$(!RefType & ""))
                LNavgCost = m14Stock_AvgCost(Trim$(!RefType & ""))
                LNavgCost_NoACM = m14Stock_AvgCost_NoACM(Trim$(!RefType & "")) '[ANDREW/] ST0909-12

                'Insert Transaction
                Call cls14StockTrans.m14Stock_AddStockTransaction(!RefType & "", !CostCode & "", !ItemCode & "", "", pRsHeader!Salesdate & "", "APIN", "", pRsHeader!ContactType & "",
                                                  pRsHeader!CustCode & "", pRsHeader!CustName & "", 0, Val(!Quantity & ""), Math.Round(Val(!UnitBase & "") * Val(1 - Val(!DiscP & "") / 100), 2),
                                                  Val(!ValueBase & ""), 0, 0, Val(pRsDetail!UnitOriginal & ""), pRsHeader!VoucherNumber & "", "", LNqtyBal,
                                                  LNavgCost, LNavgCost_NoACM, pRsDetail!Currency & "", pRsHeader!StaffCode & "", Format2Value(pRsDetail!ExchangeRate) & "",
                                                 Format2Value(pRsDetail!ValueOriginal) & "", Format2Value(pRsDetail!ValueBase) & "", Format2Value(pRsDetail!UnitBase) & "", Format2Value(pRsDetail!DiscP) & "", "")

                'Add OnHand and CostValue
                Call m14StockLocation_OnHand(!RefType & "", !CostCode & "", !ItemCode & "",
                    Val(!ValueBase & ""), Val(!Quantity & ""), New DataSet, False, , , pRsHeader!Salesdate & "")

            Else 'Reverse
                If !SubType & "" <> "" Then
                    'Add On Order
                    Call m14Stock_OnOrder(!RefType & "", Val(!Quantity & ""))
                End If

                'vSql = "DELETE FROM m14StockTrans Where REFER = '" & pRsHeader!VoucherNumber & "'"
                'cls00Connection.UpdateData(vSql)

                cls14StockTrans.m14Stock_DeleteTransaction(pRsHeader!VoucherNumber, !RefType)

                'Reduce OnHand and CostValue
                Call m14StockLocation_OnHand(!RefType & "", !CostCode & "", !ItemCode & "",
                    -Val(!ValueBase & ""), -Val(!Quantity & ""), New DataSet, False, , , pRsHeader!Salesdate & "")

            End If
        End With

    End Sub

    Public Sub m14Stock_OnOrder(ByVal pStockID As String, pQty As Double)
        Dim vSql As String

        'ADD ON onORDER
        vSql = "UPDATE m14Stock Set OnOrder = 0 WHERE " &
                "(OnOrder IS NULL or OnOrder < 0) and StockID = '" & cls00Regional.String_Filter(pStockID) & "'"
        cls00Connection.UpdateData(vSql)

        vSql = "UPDATE m14Stock Set OnOrder = OnOrder + " & pQty & " WHERE " &
                "StockID = '" & cls00Regional.String_Filter(pStockID) & "'"
        cls00Connection.UpdateData(vSql)

        Exit Sub
    End Sub

#End Region

#Region "PriceEncrypt"
    'Public Function PriceEncrypt(ByVal code As Decimal, vDecimal As Integer)  
    '    If vppStckPriceEncode = "" Then
    '        PriceEncrypt = code
    '        Exit Function
    '    End If
    '    If vppStckPriceEncode.Length < 10 Then
    '        PriceEncrypt = code
    '        Exit Function
    '    End If
    '    Dim codeFirst, codeLast, numString, codeString
    '    codeFirst = Math.Round(Int(code), 2)
    '    codeLast = Math.Round(code - codeFirst, 2)

    '    codeFirst = Trim(Str(codeFirst))
    '    codeLast = Trim(Str(codeLast))

    '    codeLast = (Mid(codeLast, 2, Len(codeLast) - 1))

    '    If vDecimal = 0 Then
    '        numString = 0
    '    Else
    '        numString = 2 - Len(codeLast)
    '    End If

    '    codeLast = codeLast + Format(numString, "0")

    '    codeString = codeFirst + codeLast



    '    For X = 1 To Len(codeString)
    '        Select Case Mid(codeString, X, 1)
    '            Case 1
    '                PriceEncrypt = PriceEncrypt + Mid(vppStckPriceEncode, 1, 1)
    '            Case 2
    '                PriceEncrypt = PriceEncrypt + Mid(vppStckPriceEncode, 2, 1)
    '            Case 3
    '                PriceEncrypt = PriceEncrypt + Mid(vppStckPriceEncode, 3, 1)
    '            Case 4
    '                PriceEncrypt = PriceEncrypt + Mid(vppStckPriceEncode, 4, 1)
    '            Case 5
    '                PriceEncrypt = PriceEncrypt + Mid(vppStckPriceEncode, 5, 1)
    '            Case 6
    '                PriceEncrypt = PriceEncrypt + Mid(vppStckPriceEncode, 6, 1)
    '            Case 7
    '                PriceEncrypt = PriceEncrypt + Mid(vppStckPriceEncode, 7, 1)
    '            Case 8
    '                PriceEncrypt = PriceEncrypt + Mid(vppStckPriceEncode, 8, 1)
    '            Case 9
    '                PriceEncrypt = PriceEncrypt + Mid(vppStckPriceEncode, 9, 1)
    '            Case 0
    '                PriceEncrypt = PriceEncrypt + Mid(vppStckPriceEncode, 10, 1)
    '        End Select
    '    Next
    'End Function

    Public Function PriceEncrypt(ByVal price As String, ByVal priceNo As Integer)
        PriceEncrypt = price
        If vppStckPriceEncode = "" Then Exit Function
        Try
            Dim encode As String = "", strLeft As String, index As Integer

            Select Case priceNo
                Case 1
                    If vppStckPriceEncode.Contains(";") Then
                        index = vppStckPriceEncode.IndexOf(";")
                        encode = Mid(vppStckPriceEncode, 1, index)
                    Else
                        encode = vppStckPriceEncode
                    End If
                Case 2
                    If vppStckPriceEncode.Contains(";") = False Then Exit Function
                    index = vppStckPriceEncode.IndexOf(";")
                    strLeft = vppStckPriceEncode.Substring(index + 1)
                    If strLeft.Contains(";") Then
                        index = strLeft.IndexOf(";")
                        encode = Mid(strLeft, 1, index)
                    Else
                        encode = strLeft
                    End If
                Case 3
                    If vppStckPriceEncode.Contains(";") = False Then Exit Function
                    index = vppStckPriceEncode.IndexOf(";")
                    strLeft = vppStckPriceEncode.Substring(index + 1)
                    If strLeft.Contains(";") = False Then Exit Function
                    index = strLeft.IndexOf(";")
                    strLeft = strLeft.Substring(index + 1)

                    If strLeft.Contains(";") Then
                        index = strLeft.IndexOf(";")
                        encode = Mid(strLeft, 1, index)
                    Else
                        encode = strLeft
                    End If
                Case 4
                    If vppStckPriceEncode.Contains(";") = False Then Exit Function
                    index = vppStckPriceEncode.IndexOf(";")
                    strLeft = vppStckPriceEncode.Substring(index + 1)
                    If strLeft.Contains(";") = False Then Exit Function
                    index = strLeft.IndexOf(";")
                    strLeft = strLeft.Substring(index + 1)
                    If strLeft.Contains(";") = False Then Exit Function
                    index = strLeft.IndexOf(";")
                    strLeft = strLeft.Substring(index + 1)

                    If strLeft.Contains(";") Then
                        index = strLeft.IndexOf(";")
                        encode = Mid(strLeft, 1, index)
                    Else
                        encode = strLeft
                    End If

                Case 5
                    If vppStckPriceEncode.Contains(";") = False Then Exit Function
                    index = vppStckPriceEncode.IndexOf(";")
                    strLeft = vppStckPriceEncode.Substring(index + 1)
                    If strLeft.Contains(";") = False Then Exit Function
                    index = strLeft.IndexOf(";")
                    strLeft = strLeft.Substring(index + 1)
                    If strLeft.Contains(";") = False Then Exit Function
                    index = strLeft.IndexOf(";")
                    strLeft = strLeft.Substring(index + 1)
                    If strLeft.Contains(";") = False Then Exit Function
                    index = strLeft.IndexOf(";")
                    strLeft = strLeft.Substring(index + 1)


                    If strLeft.Contains(";") Then
                        index = strLeft.IndexOf(";")
                        encode = Mid(strLeft, 1, index)
                    Else
                        encode = strLeft
                    End If

                Case 6
                    If vppStckPriceEncode.Contains(";") = False Then Exit Function
                    index = vppStckPriceEncode.IndexOf(";")
                    strLeft = vppStckPriceEncode.Substring(index + 1)
                    If strLeft.Contains(";") = False Then Exit Function
                    index = strLeft.IndexOf(";")
                    strLeft = strLeft.Substring(index + 1)
                    If strLeft.Contains(";") = False Then Exit Function
                    index = strLeft.IndexOf(";")
                    strLeft = strLeft.Substring(index + 1)
                    If strLeft.Contains(";") = False Then Exit Function
                    index = strLeft.IndexOf(";")
                    strLeft = strLeft.Substring(index + 1)
                    If strLeft.Contains(";") = False Then Exit Function
                    index = strLeft.IndexOf(";")
                    strLeft = strLeft.Substring(index + 1)

                    If strLeft.Contains(";") Then
                        index = strLeft.IndexOf(";")
                        encode = Mid(strLeft, 1, index)
                    Else
                        encode = strLeft
                    End If
                Case 7
                    If vppStckPriceEncode.Contains(";") = False Then Exit Function
                    index = vppStckPriceEncode.IndexOf(";")
                    strLeft = vppStckPriceEncode.Substring(index + 1)
                    If strLeft.Contains(";") = False Then Exit Function
                    index = strLeft.IndexOf(";")
                    strLeft = strLeft.Substring(index + 1)
                    If strLeft.Contains(";") = False Then Exit Function
                    index = strLeft.IndexOf(";")
                    strLeft = strLeft.Substring(index + 1)
                    If strLeft.Contains(";") = False Then Exit Function
                    index = strLeft.IndexOf(";")
                    strLeft = strLeft.Substring(index + 1)
                    If strLeft.Contains(";") = False Then Exit Function
                    index = strLeft.IndexOf(";")
                    strLeft = strLeft.Substring(index + 1)

                    If strLeft.Contains(";") = False Then Exit Function
                    index = strLeft.IndexOf(";")
                    strLeft = strLeft.Substring(index + 1)

                    If strLeft.Contains(";") Then
                        index = strLeft.IndexOf(";")
                        encode = Mid(strLeft, 1, index)
                    Else
                        encode = strLeft
                    End If
            End Select
            If encode = "" Then Exit Function
            If encode.Length < 10 Then Exit Function
            Dim encrypt As String = ""
            For i = 1 To Len(price)
                Select Case Mid(price, i, 1)
                    Case 1
                        encrypt = encrypt + Mid(encode, 1, 1)
                    Case 2
                        encrypt = encrypt + Mid(encode, 2, 1)
                    Case 3
                        encrypt = encrypt + Mid(encode, 3, 1)
                    Case 4
                        encrypt = encrypt + Mid(encode, 4, 1)
                    Case 5
                        encrypt = encrypt + Mid(encode, 5, 1)
                    Case 6
                        encrypt = encrypt + Mid(encode, 6, 1)
                    Case 7
                        encrypt = encrypt + Mid(encode, 7, 1)
                    Case 8
                        encrypt = encrypt + Mid(encode, 8, 1)
                    Case 9
                        encrypt = encrypt + Mid(encode, 9, 1)
                    Case 0
                        encrypt = encrypt + Mid(encode, 10, 1)
                    Case "."
                        If encode.Length > 10 Then encrypt = encrypt + Mid(encode, 11, 1)
                End Select
            Next
            PriceEncrypt = encrypt
        Catch ex As Exception
            MsgBox("<z14Stock.PriceEncrypt> " & ex.Message)
        End Try
    End Function




    Public Function QtyEncrypt(ByVal price As String)
        QtyEncrypt = price
        If Val(price) = 0 Then QtyEncrypt = "" : Exit Function
        If vppStckQtyEncode = "" Then Exit Function
        Try
            Dim encode As String = vppStckQtyEncode

            If encode = "0123456789." Then Exit Function
            If encode.Length < 10 Then Exit Function

            Dim encrypt As String = ""
            For i = 1 To Len(price)
                Select Case Mid(price, i, 1)
                    Case 0
                        encrypt = encrypt + Mid(encode, 1, 1)
                    Case 1
                        encrypt = encrypt + Mid(encode, 2, 1)
                    Case 2
                        encrypt = encrypt + Mid(encode, 3, 1)
                    Case 3
                        encrypt = encrypt + Mid(encode, 4, 1)
                    Case 4
                        encrypt = encrypt + Mid(encode, 5, 1)
                    Case 5
                        encrypt = encrypt + Mid(encode, 6, 1)
                    Case 6
                        encrypt = encrypt + Mid(encode, 7, 1)
                    Case 7
                        encrypt = encrypt + Mid(encode, 8, 1)
                    Case 8
                        encrypt = encrypt + Mid(encode, 9, 1)
                    Case 9
                        encrypt = encrypt + Mid(encode, 10, 1)
                    Case "."
                        If encode.Length > 10 Then encrypt = encrypt + Mid(encode, 11, 1)
                End Select
            Next
            QtyEncrypt = encrypt
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function CostEncrypt(ByVal price As String)
        CostEncrypt = price
        If IsNumeric(price) = False Then Exit Function
        If vppStckCostEncode = "" Then Exit Function
        If vppStckCostEncode.Contains(";") = False Then Exit Function
        If vppStckCostEncode.IndexOf(";") = vppStckCostEncode.LastIndexOf(";") Then Exit Function
        Try
            Dim decNum As Integer = 0
            If price.Contains(".") Then decNum = price.Substring(price.IndexOf(".") + 1).Length
            Dim encode As String = vppStckCostEncode
            Dim interval As String = encode.Substring(encode.IndexOf(";") + 1)
            encode = interval.Substring(interval.IndexOf(";") + 1)
            interval = interval.Substring(0, interval.IndexOf(";"))
            If IsNumeric(interval) = False Then Exit Function
            If encode.Length < 10 Then Exit Function
            price = Val(price) * interval
            If decNum > 0 Then
                Dim formatStr As String = ""
                For i = 1 To decNum
                    formatStr = formatStr & "0"
                Next
                formatStr = "0." & formatStr
                price = Format(Val(price), formatStr)
            End If
            Dim encrypt As String = ""
            For i = 1 To Len(price)
                Select Case Mid(price, i, 1)
                    Case 0
                        encrypt = encrypt + Mid(encode, 1, 1)
                    Case 1
                        encrypt = encrypt + Mid(encode, 2, 1)
                    Case 2
                        encrypt = encrypt + Mid(encode, 3, 1)
                    Case 3
                        encrypt = encrypt + Mid(encode, 4, 1)
                    Case 4
                        encrypt = encrypt + Mid(encode, 5, 1)
                    Case 5
                        encrypt = encrypt + Mid(encode, 6, 1)
                    Case 6
                        encrypt = encrypt + Mid(encode, 7, 1)
                    Case 7
                        encrypt = encrypt + Mid(encode, 8, 1)
                    Case 8
                        encrypt = encrypt + Mid(encode, 9, 1)
                    Case 9
                        encrypt = encrypt + Mid(encode, 10, 1)
                    Case "."
                        If encode.Length > 10 Then encrypt = encrypt + Mid(encode, 11, 1)
                End Select
            Next
            CostEncrypt = encrypt
        Catch ex As Exception
            MsgBox("<z14Stock.CostEncrypt> " & ex.Message)
        End Try
    End Function
#End Region

#Region "PART NO"
    Public Sub m14VendPartNoLog_Insert(ByVal pLogID As String, ByVal pStockID As String, ByVal pVendID As String, ByVal pAction As String,
                                       ByVal pPartNo As String, ByVal pPartDesc As String, ByVal pModule As String, ByVal pFileRef As String,
                                       ByVal pSourceSQLID As Integer, ByVal pLog As String)

        Try
            Dim vEventCode As Integer = cls00Common.InitSqlCode("m14VendPartNoLog ", "StockID", "StaffID", vpStaffId, vpConnStr)

            ' Position the Parameter in the SQL Update string
            Dim strSql As String = "UPDATE m14VendPartNoLog SET " &
                                    " LogID=@LogID , " &
                                    " StockID=@StockID , " &
                                    " VendID=@VendID , " &
                                    " Action=@Action , " &
                                    " PartNo=@PartNo , " &
                                    " PartDesc=@PartDesc, " &
                                    " Module=@Module, " &
                                    " LogDate=getDate(), " &
                                    " FileRef=@FileRef, " &
                                    " StaffID=@StaffID, " &
                                    " Log=@Log, " &
                                    " SourceSQLID=@SourceSQLID " &
                                    " WHERE Code =@Code "

            ' Establish Connection 
            Dim conn As New SqlConnection(vpConnStr)
            conn.Open()

            Dim dsFieldLength As New DataSet
            dsFieldLength = pGetTableFields("m14VendPartNoLog", vpConnStr)

            ' Create Command  
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            ' Add Command Parameters 
            cmdSql.Parameters.Add(New SqlParameter("@LogID", SqlDbType.NVarChar)).Value = Strings.Left(pLogID, pGetFieldLength(dsFieldLength, "LogID"))
            cmdSql.Parameters.Add(New SqlParameter("@StockID", SqlDbType.NVarChar)).Value = Strings.Left(pStockID, pGetFieldLength(dsFieldLength, "StockID"))
            cmdSql.Parameters.Add(New SqlParameter("@VendID", SqlDbType.NVarChar)).Value = Strings.Left(pVendID, pGetFieldLength(dsFieldLength, "VendID"))
            cmdSql.Parameters.Add(New SqlParameter("@Action", SqlDbType.NVarChar)).Value = Strings.Left(pAction, pGetFieldLength(dsFieldLength, "Action"))
            cmdSql.Parameters.Add(New SqlParameter("@PartNo", SqlDbType.NVarChar)).Value = Strings.Left(pPartNo, pGetFieldLength(dsFieldLength, "PartNo"))
            cmdSql.Parameters.Add(New SqlParameter("@PartDesc", SqlDbType.NVarChar)).Value = Strings.Left(pPartDesc, pGetFieldLength(dsFieldLength, "PartDesc"))
            cmdSql.Parameters.Add(New SqlParameter("@Module", SqlDbType.NVarChar)).Value = Strings.Left(pModule, pGetFieldLength(dsFieldLength, "Module"))
            cmdSql.Parameters.Add(New SqlParameter("@FileRef", SqlDbType.NVarChar)).Value = Strings.Left(pFileRef, pGetFieldLength(dsFieldLength, "FileRef"))
            cmdSql.Parameters.Add(New SqlParameter("@StaffID", SqlDbType.NVarChar)).Value = Strings.Left(vpStaffId, pGetFieldLength(dsFieldLength, "StaffID"))
            cmdSql.Parameters.Add(New SqlParameter("@Log", SqlDbType.NVarChar)).Value = Strings.Left(pLog, pGetFieldLength(dsFieldLength, "Log"))
            cmdSql.Parameters.Add(New SqlParameter("@SourceSQLID", SqlDbType.Decimal)).Value = pSourceSQLID
            cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal)).Value = vEventCode

            ' Execute Query
            cmdSql.ExecuteNonQuery()
            Call cls00Common.pProcessNullFields("m14VendPartNoLog", vpConnStr, "code=" & vEventCode)

            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        Catch ex As Exception
            MsgBox("<z14Stock.m14VendPartNoLog_Insert> " & ex.Message)
        End Try

    End Sub
#End Region

#Region "STOCCK ADJUSTMENT"
    Public Sub Update_StockAdjustment(ByVal pRsHeader As DataSet, ByVal pRsDetail As DataSet, ByVal i As Integer, ByVal pAction As String, ByVal pUAVGCOST_NOACM As Decimal, ByVal pQTYBAL As Decimal)
        Try
            Dim vSql As String
            Dim LNtrid As Double
            Dim vRsTemp As New DataSet

            With pRsDetail
                Dim avgCost As Decimal = cls14Stock.m14Stock_AvgCost(GetDsValue(pRsDetail, "stockid", i))

                If pAction = "U" Then
                    Dim vDocRef As String = cls00DocControl.DocControl_Add("STRN", 6, cls00Regional.Period_SetNow)
                    'Insert Transaction                            
                    Dim QtyIN As Decimal = 0, QtyOut As Decimal = 0
                    If Val(GetDsValue(pRsDetail, "VarQty", i)) >= 0 Then
                        QtyIN = Math.Abs(Val(GetDsValue(pRsDetail, "VarQty", i)))
                    Else
                        QtyOut = Math.Abs(Val(GetDsValue(pRsDetail, "VarQty", i)))
                    End If
                    Call cls14StockTrans.m14Stock_AddStockTransaction(GetDsValue(pRsDetail, "stockid", i), GetDsValue(pRsDetail, "Location", i), GetDsValue(pRsDetail, "stkloca", i),
                                                      "", GetDsValue(pRsHeader, "AdjustDate"), "ADJT", "", "", "", "", QtyOut, QtyIN, Val(GetDsValue(pRsDetail, "avgcost", i)),
                                                      Val(GetDsValue(pRsDetail, "VARIANCE", i)), 0, 0, Format2Value(GetDsValue(pRsDetail, "avgcost", i)), GetDsValue(pRsHeader, "AdjustNo"), vDocRef, Val(pQTYBAL),
                                                      Val(GetDsValue(pRsDetail, "avgcost", i)), Val(pUAVGCOST_NOACM), "", GetDsValue(pRsHeader, "CheckBy"))

                    If m14StockAdjustmentdet_UniqueID_Exist(GetDsValue(pRsDetail, "AdjustNo", i), GetDsValue(pRsDetail, "stockid", i)) = True Then
                        Dim LStype As String

                        vSql = "SELECT * FROM m14stockadjustdetitem " _
                             & "WHERE 1=1 " _
                             & "AND Checked = 0 " _
                             & "AND RefDetCode = " & Val(GetDsValue(pRsDetail, "Code", i))
                        vRsTemp = cls00Connection.getDataSet(vSql)

                        With vRsTemp
                            If RowCount(vRsTemp) > 0 Then
                                For ii = 0 To RowCount(vRsTemp) - 1
                                    If StockItemCode_Exist(GetDsValue(pRsDetail, "stockid", i), GetDsValue(vRsTemp, "IDNO", ii), GetDsValue(vRsTemp, "code", ii)) = True Then
                                        vSql = "UPDATE m14StockItem SET LastAddEditDate=GETDATE(), Status = 'I',OutSource='ADJT',OutRef='" & GetDsValue(vRsTemp, "AdjustNo", ii) & "',OutPrice='0.00',OutDate=CONVERT(DATETIME,'" & GetDsValue(pRsHeader, "AdjustDate") & "', 103) " _
                                             & "WHERE StockID = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "stockid", i)) & "' " _
                                             & "AND IDNo = '" & GetDsValue(vRsTemp, "IDNO", ii) & "" & "' " _
                                             & "AND GrndetItemCode = '" & GetDsValue(vRsTemp, "code", ii) & "' "
                                    Else
                                        vSql = "UPDATE m14StockItem SET LastAddEditDate=GETDATE(), Status = 'I',OutSource='ADJT',OutRef='" & GetDsValue(vRsTemp, "AdjustNo", ii) & "',OutPrice='0.00',OutDate=CONVERT(DATETIME,'" & GetDsValue(pRsHeader, "AdjustDate") & "', 103) ,GRNdetItemcode='" & GetDsValue(vRsTemp, "code", ii) & "'" _
                                             & "WHERE StockID = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "stockid", i)) & "' " _
                                             & "AND IDNo = '" & GetDsValue(vRsTemp, "IDNO", ii) & "" & "' " _
                                             & "AND status = 'O' "
                                    End If
                                    cls00Connection.UpdateData(vSql)
                                Next ii
                            End If
                        End With

                        vSql = "SELECT * FROM m14stockadjustdetitem " _
                             & "WHERE 1=1 " _
                             & "AND Checked = 1 and UniqueCode=0 " _
                             & "AND RefDetCode = " & Val(GetDsValue(pRsDetail, "Code", i))
                        vRsTemp = cls00Connection.getDataSet(vSql)

                        With vRsTemp
                            If RowCount(vRsTemp) > 0 Then
                                For ii = 0 To RowCount(vRsTemp) - 1

                                    Dim vCost As Decimal = 0

                                    If GetDsValue(pRsHeader, "valueby").Trim = "AVGCOST" Then
                                        vCost = Val(GetDsValue(pRsDetail, "AvgCost", i))
                                    Else
                                        vCost = Val(GetDsValue(pRsDetail, "EstCost", i))
                                    End If

                                    Dim initSQLCode As Integer = cls00Common.InitSqlCode("m14StockItem", "idno", "StaffID", vpStaffId, vpConnStr)

                                    vSql = "UPDATE m14StockItem SET EntryDate=GETDATE(),LastAddEditDate=GETDATE(), Status = 'O',InSource='ADJT',InRef='" & GetDsValue(vRsTemp, "AdjustNo", ii) & "',InCost='" & vCost & "',InDate=CONVERT(DATETIME,'" & GetDsValue(pRsHeader, "AdjustDate") & "', 103) " _
                                             & ",StockID = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "stockid", i)) & "' " _
                                             & ",IDNo = '" & GetDsValue(vRsTemp, "IDNO", ii) & "" & "' " _
                                             & ",Location = '" & GetDsValue(pRsDetail, "Location", i) & "" & "' " _
                                             & ",StkLoca = '" & GetDsValue(pRsDetail, "StkLoca", i) & "" & "' " _
                                             & ",GrndetItemCode = '" & GetDsValue(vRsTemp, "code", ii) & "' " _
                                             & ",LastAddEditStaff = '" & vpStaffId & "' " _
                                             & " where code=" & initSQLCode
                                    cls00Connection.UpdateData(vSql)
                                    cls00Connection.UpdateData("update m14stockadjustdetitem set UniqueCode=" & initSQLCode & " where code='" & GetDsValue(vRsTemp, "code", ii) & "'")
                                Next ii
                            End If
                        End With

                        LStype = "ADJT"

                        vRsTemp = New DataSet
                        vRsTemp = cls00Connection.getDataSet("SELECT top 1 code FROM m14StockTrans WHERE DocRef = '" &
                           cls00Regional.String_Filter(vDocRef) & "' ORDER BY code DESC ")
                        If RowCount(vRsTemp) > 0 Then LNtrid = Val(GetDsValue(vRsTemp, "code"))

                        vSql = "INSERT INTO m14StockItemTrans (TRID,StockID,LOCATION,STKLOCA," &
                            "TRDATE,TRTYPE,CTYPE,CCODE,CNAME,QTYOUT,UCOST,TCOST,TPRICE," &
                            "REFER,DOCREF,IDNo,STAFFID) SELECT " & LNtrid & ",A.StockID,A.Location,A.StkLoca, " &
                            "CONVERT(DATETIME,'" & GetDsValue(pRsHeader, "AdjustDate") & "', 103), " &
                            "'" & LStype & "', " &
                            "'', " &
                            "'', " &
                            "'', " &
                            "1,A.ActualQty,0,A.EstCost+A.AvgCost,A.AdjustNo" & ", " &
                            "'" & vDocRef & "', B.IDNo, " &
                            "'" & cls00Regional.String_Filter(GetDsValue(pRsHeader, "staffid")) & "' " &
                            "FROM m14StockAdjustdet A, m14StockAdjustdetitem B WHERE " &
                            "A.AdjustNo = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "AdjustNo", i)) & "' AND " &
                            "A.StockID = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "stockid", i)) & "' AND " &
                            "A.AdjustNo = B.AdjustNo AND " &
                            "A.StockID = B.StockID AND " &
                            "B.Checked = 0 "

                        cls00Connection.UpdateData(vSql)
                    End If
                Else 'Reverse
                    'vSql = "DELETE FROM m14StockTrans Where REFER = '" & GetDsValue(pRsHeader, "AdjustNo") & "'"
                    'cls00Connection.UpdateData(vSql)

                    cls14StockTrans.m14Stock_DeleteTransaction(GetDsValue(pRsHeader, "AdjustNo"), GetDsValue(pRsDetail, "stockid", i))


                    vSql = "SELECT * FROM m14stockadjustdetitem " _
                             & "WHERE 1=1 " _
                             & "AND Checked = 0 " _
                             & "AND RefDetCode = " & Val(GetDsValue(pRsDetail, "Code", i))
                    vRsTemp = cls00Connection.getDataSet(vSql)

                    With vRsTemp
                        If RowCount(vRsTemp) > 0 Then
                            For iii = 0 To RowCount(vRsTemp) - 1
                                vSql = "UPDATE m14StockItem SET Status = 'O' " _
                                     & " ,OutSource='' " _
                                     & " ,OutRef='' " _
                                     & " ,OutPrice=0 " _
                                     & " ,OutDate=null " _
                                     & " WHERE StockID = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "stockid", i)) & "' " _
                                     & " AND IDNo = '" & GetDsValue(vRsTemp, "IDNO", iii) & "' and  GRNdetItemcode ='" & cls00Regional.String_Filter(GetDsValue(vRsTemp, "code", iii)) & "' "
                                cls00Connection.UpdateData(vSql)
                            Next iii
                        End If
                    End With

                    vSql = "SELECT * FROM m14stockadjustdetitem " _
                             & "WHERE 1=1 " _
                             & "AND NewStockItem = 1 " _
                             & "AND RefDetCode = " & Val(GetDsValue(pRsDetail, "Code", i))
                    vRsTemp = cls00Connection.getDataSet(vSql)

                    With vRsTemp
                        If RowCount(vRsTemp) > 0 Then
                            For ii = 0 To RowCount(vRsTemp) - 1
                                cls00Connection.UpdateData("delete from m14StockItem where code=" & Val(GetDsValue(vRsTemp, "UniqueCode", ii)))
                                'cls00Connection.UpdateData("delete from m14stockadjustdetitem where code=" & Val(GetDsValue(vRsTemp, "Code", ii)))
                            Next ii
                        End If
                    End With

                    vSql = "DELETE FROM m14StockItemTrans WHERE REFER = '" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "AdjustNo", i)) & "' "
                    cls00Connection.UpdateData(vSql)
                End If
            End With
        Catch ex As Exception
            MsgBox("<z14Stock.Update_StockAdjustment> " & ex.Message)
        End Try
    End Sub

    Public Function m14StockAdjustmentdet_UniqueID_Exist(ByVal pGrNote As String, ByVal pStockID As String, Optional ByVal pDocType As String = "", Optional ByVal pCode As Integer = 0) As Boolean
        Try
            Dim vRsTemp As New DataSet
            Dim strQuery As String = ""
            strQuery = "SELECT * FROM m14stockadjustdetitem WHERE " &
                    "AdjustNo = '" & cls00Regional.String_Filter(pGrNote) & "' AND " &
                    "StockID = '" & cls00Regional.String_Filter(pStockID) & "' "

            If Trim(pDocType) <> "" Then
                strQuery += " and DocType='" & pDocType & "' "
            End If

            If pCode <> 0 Then
                strQuery += " and RefDetCode=" & pCode & " "
            End If

            vRsTemp = cls00Connection.getDataSet(strQuery)
            If RowCount(vRsTemp) <= 0 Then
                m14StockAdjustmentdet_UniqueID_Exist = False
            Else
                m14StockAdjustmentdet_UniqueID_Exist = True
            End If
            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            m14StockAdjustmentdet_UniqueID_Exist = False
            MsgBox("<z14Stock.m14StockAdjustmentdet_UniqueID_Exist> " & ex.Message)
        End Try
    End Function

#End Region

#Region "STOCK TRANSACTION"





#End Region

#Region "SUPPLIER CONFIRM"

    Public Function m14SupplierConfirm_ItemReplacement(ByVal pCode As Decimal, ByVal pNewStockID As String, ByVal pNewPartNo As String,
                                          ByVal pNewDescription As String, ByVal pReplaceQuantity As Decimal, ByVal pLink As String) As Boolean

        m14SupplierConfirm_ItemReplacement = False

        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m14SupplierConfirmDet WHERE CODE=" & pCode)
        If vpMod0732 And vppPoDocumentRevLog And vppItemReplacementLog Then
            cls14Stock.m14SupplierConfirmation_GenPoNextRev(GetDsValue(dsTmp, "ConfirmationNo"))
        End If

        If RowCount(dsTmp) > 0 Then

            Dim dsFieldLength As DataSet = pGetTableFields("m14SupplierConfirmDet", vpConnStr)

            Dim NewStockID As String = Strings.Left(pNewStockID, pGetFieldLength(dsFieldLength, "StockID"))
            Dim NewPartNo As String = Strings.Left(pNewStockID, pGetFieldLength(dsFieldLength, "PartNo"))
            Dim NewDescription As String = Strings.Left(pNewStockID, pGetFieldLength(dsFieldLength, "Descrip1"))

            Dim NewPICode As Decimal = 0

            If pReplaceQuantity = Val(GetDsValue(dsTmp, "Qty")) Then
                NewPICode = pCode
                Dim oriregtype As String = ""
                If vppRemainOriginalQuoteStockID Then
                    oriregtype = GetDsValue(dsTmp, "OrigStockID")
                    If oriregtype.Trim = "" Then
                        oriregtype = ",OrigStockID=N'" & cls00Regional.String_Filter(GetDsValue(dsTmp, "StockID")) & "' "
                    Else
                        oriregtype = ""
                    End If
                Else
                    oriregtype = ",OrigStockID=N'" & cls00Regional.String_Filter(GetDsValue(dsTmp, "StockID")) & "' "
                End If
                cls00Connection.UpdateData("UPDATE m14SupplierConfirmDet SET StockID=N'" & cls00Regional.String_Filter(NewStockID) & "', " &
                                           "PartNo=N'" & cls00Regional.String_Filter(NewPartNo) & "', " &
                                           "Descrip1=N'" & cls00Regional.String_Filter(NewDescription) & "' " &
                                          oriregtype &
                                           "WHERE CODE=" & pCode)
            Else
                NewPICode = cls00Common.InitSqlCode("m14SupplierConfirmDet", "ConfirmationNo", "EntryStaff", vpStaffId, vpConnStr)

                Dim Ratio As Decimal = pReplaceQuantity / Val(GetDsValue(dsTmp, "Qty"))
                Dim Qty As Decimal = pReplaceQuantity
                Dim OValue As Decimal = Val(GetDsValue(dsTmp, "OValue")) * Ratio

                Dim strSql As String = ""
                strSql = "UPDATE m14SupplierConfirmDet SET " &
                                "Qty=" & Val(GetDsValue(dsTmp, "Qty")) - Qty & ", " &
                                "OValue=" & Val(GetDsValue(dsTmp, "OValue")) - OValue & ", " &
                                "LastAddEditStaff=N'" & cls00Regional.String_Filter(vpStaffId) & "', " &
                                "LastAddEditDate=GetDate() " &
                                "WHERE Code=" & pCode

                cls00Connection.UpdateData(strSql)
                Dim oriregtype As String = ""
                If vppRemainOriginalQuoteStockID Then
                    oriregtype = GetDsValue(dsTmp, "OrigStockID")
                    If oriregtype = "" Then
                        oriregtype = ",OrigStockID=Old.StockID "
                    Else
                        oriregtype = ",OrigStockID='" + oriregtype + "' "
                    End If
                Else
                    oriregtype = ",OrigStockID=Old.StockID "
                End If

                strSql = "UPDATE m14SupplierConfirmDet SET " &
                                "ConfirmationNo=Old.ConfirmationNo, " &
                                "StockID=N'" & cls00Regional.String_Filter(NewStockID) & "', " &
                                "Descrip1=N'" & cls00Regional.String_Filter(NewDescription) & "', " &
                                "PartNo=N'" & cls00Regional.String_Filter(NewPartNo) & "', " &
                                "Qty=" & Qty & ", " &
                                "UnitMS=Old.UnitMS, " &
                                "Curr=Old.Curr, " &
                                "OUnitPr=Old.OUnitPr, " &
                                "OValue=" & OValue & ", " &
                                "PoNumber=Old.PoNumber, " &
                                "PoSQLCode=Old.PoSQLCode, " &
                                "SupplierID=Old.SupplierID, " &
                                "CustID=Old.CustID, " &
                                "SONo=Old.SONo, " &
                                "SOSQLCode=Old.SOSQLCode, " &
                                "EntryStaff=N'" & cls00Regional.String_Filter(vpStaffId) & "', " &
                                "EntryDate=GetDate(), " &
                                "LastAddEditStaff=N'" & cls00Regional.String_Filter(vpStaffId) & "', " &
                                "LastAddEditDate=GetDate(), " &
                                "SubCode=Old.SubCode, " &
                                "ExchangeRate=Old.ExchangeRate, " &
                                "DiscP=Old.DiscP " &
                                oriregtype &
                                "FROM (SELECT * FROM m14SupplierConfirmDet WHERE CODE=" & pCode & ") Old " &
                                "WHERE m14SupplierConfirmDet.Code=" & NewPICode

                cls00Connection.UpdateData(strSql)
            End If
            If vppItemReplacementLog Then
                Call pInsertPoRevLog("REPLACEADD", NewPICode, pReplaceQuantity)
            End If

            If pLink = "SC" Then
                Call cls02Po.m02Po_ItemReplacement(Val(GetDsValue(dsTmp, "PoSQLCode")), pNewStockID, pNewPartNo, pNewDescription, pReplaceQuantity, pLink)
            End If
        End If

        dsTmp.Clear()
        dsTmp.Dispose()

        m14SupplierConfirm_ItemReplacement = True

    End Function

    Public Sub m14SupplierConfirm_Void(ByVal supplierConfirmationNo As String)
        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m14SupplierConfirm WHERE ConfirmationNo='" & cls00Regional.String_Filter(supplierConfirmationNo) & "'")
            If RowCount(dsTmp) > 0 Then
                cls00Connection.UpdateData("UPDATE m14SupplierConfirm SET ST='V' WHERE ConfirmationNo='" & cls00Regional.String_Filter(supplierConfirmationNo) & "'")
            End If
        End Using
    End Sub


#End Region

#Region "ASSEMBLE / DISASSEMBLE"

    Public Sub pGetDefaultWHLoca(ByVal pStockID As String, ByRef pDefWH As String, ByRef pDefLoca As String)
        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT DefaultLocation, DefaultStkLoca FROM m14Stock WHERE StockID='" & cls00Regional.String_Filter(pStockID) & "'")
        If RowCount(dsTmp) > 0 Then
            pDefWH = GetDsValue(dsTmp, "DefaultLocation")
            pDefLoca = GetDsValue(dsTmp, "DefaultStkLoca")
        Else
            pDefWH = ""
            pDefLoca = ""
        End If

        dsTmp.Clear()
        dsTmp.Dispose()
    End Sub

    Public Function m14Assemble_VerifyAssemble(ByVal pDocuID As String, ByVal pProcessQty As Decimal, ByVal pCompLocation As String, ByVal pCompStkLoca As String) As Boolean
        m14Assemble_VerifyAssemble = False

        Dim ds14KitDet As DataSet = cls00Connection.getDataSet("SELECT * FROM m14KitDet WHERE DocuID='" & cls00Regional.String_Filter(pDocuID) & "'")

        If RowCount(ds14KitDet) <= 0 Then
            MsgBox("Nothing to disassemble for this product!")
            Exit Function
        End If

        Dim strQuery As String = "SELECT ONHAND FROM m14StockOnhand WHERE 1=1 "
        Dim dblProcessedQty As Decimal = pProcessQty
        Dim strCond As String = ""

        For i = 0 To RowCount(ds14KitDet) - 1
            Dim strStockID As String = GetDsValue(ds14KitDet, "StockID", i)
            Dim dblEachRequiredQty As Decimal = Format2Value(GetDsValue(ds14KitDet, "UseQty", i)) + Format2Value(GetDsValue(ds14KitDet, "WasteQty", i))

            If vppDefStockWHLocaForAssembly Then
                Call pGetDefaultWHLoca(GetDsValue(ds14KitDet, "StockID", i), pCompLocation, pCompStkLoca)
            End If

            strCond = " And STOCKID='" & cls00Regional.String_Filter(strStockID) & "' And LOCATION = '" & cls00Regional.String_Filter(pCompLocation) & "' And STKLOCA='" &
                            cls00Regional.String_Filter(pCompStkLoca) & "' "

            Dim dsStckOnHand As DataSet = cls00Connection.getDataSet(strQuery + strCond)

            If RowCount(dsStckOnHand) > 1 Then
                MsgBox("Duplicate stock id in the same stock location")
                Exit Function
            ElseIf RowCount(dsStckOnHand) = 0 Then
                MsgBox("The stock id [" & strStockID & "] in the stock location [" & pCompLocation & "] does not exist")
                Exit Function
            End If

            If Format2Value(GetDsValue(dsStckOnHand, "ONHAND")) < dblEachRequiredQty * dblProcessedQty Then
                MsgBox("Components [" & strStockID & "] quantity not enough")
                Exit Function
            End If

            dsStckOnHand.Clear()
            dsStckOnHand.Dispose()
        Next

        ds14KitDet.Clear()
        ds14KitDet.Dispose()

        m14Assemble_VerifyAssemble = True

    End Function

    Public Sub m14Assemble_DoAssemble(ByVal pCode As Decimal, ByVal pProcessQty As Decimal, ByVal pCompLocation As String, ByVal pCompStkLoca As String,
                                      ByVal pProductLocation As String, ByVal pProductStkLoca As String, ByVal pFinishDate As String)

        Dim ds14KitAssembly As DataSet = cls00Connection.getDataSet("SELECT IsNull(Qty, 0)-IsNull(QtyFinished, 0) As BalQty, * FROM m14KitAssembly WHERE Code=" & pCode)
        If RowCount(ds14KitAssembly) > 0 Then

            Dim ProductID As String = GetDsValue(ds14KitAssembly, "StockID")
            Dim WkOrder As String = GetDsValue(ds14KitAssembly, "WkOrder")
            Dim DocuID As String = GetDsValue(ds14KitAssembly, "DocuID")
            Dim ds14KitDet As DataSet = cls00Connection.getDataSet("SELECT * FROM m14KitDet WHERE DocuID='" & cls00Regional.String_Filter(DocuID) & "'")

            Call m14Assemble_UpdateComponentOnHand(ds14KitDet, pProcessQty, pCompLocation, pCompStkLoca, "A")
            Call m14Assemble_UpdateProductOnhand(ProductID, pProcessQty, pCompLocation, pCompStkLoca, pProductLocation, pProductStkLoca)
            Call m14Assemble_UpdateComponentTrans(ds14KitDet, pProcessQty, pCompLocation, pCompStkLoca, pFinishDate, WkOrder, DocuID, "A")
            Call m14Assemble_UpdateProductTrans(ProductID, pProcessQty, pProductLocation, pProductStkLoca, pFinishDate, WkOrder, DocuID)
            Call m14Assemble_UpdateKitTrans(ProductID, pProcessQty, pFinishDate, WkOrder, DocuID)

            MsgBox("Product ID: " & ProductID & Chr(13) & Chr(13) &
                   "Total Quantity: " & pProcessQty & Chr(13) & Chr(13) &
                   "Had Been Assembled." & Chr(13) & Chr(13) &
                   "Process Done", vbInformation)

            cls00Connection.UpdateData("UPDATE m14KitAssembly SET QtyFinished = (SELECT ISNULL(SUM(Qty),0) FROM m14KitTransaction WHERE WkOrder='" & cls00Regional.String_Filter(WkOrder) &
                                       "' AND StockID='" & cls00Regional.String_Filter(ProductID) & "') WHERE Code = " & pCode)
            cls00Connection.UpdateData("UPDATE m14KitAssembly SET Status = 'C' WHERE Qty=QtyFinished And Code = " & pCode)

            ds14KitDet.Clear()
            ds14KitDet.Dispose()
        End If

        ds14KitAssembly.Clear()
        ds14KitAssembly.Dispose()

    End Sub

    Private Function m14Assemble_UpdateComponentOnHand(ByVal pDs14KitDet As DataSet, ByVal pProcessQty As Decimal, ByVal pCompLocation As String,
                                                       ByVal pCompStkLoca As String, ByVal pAction As String) As Boolean
        m14Assemble_UpdateComponentOnHand = False

        For x As Integer = 0 To RowCount(pDs14KitDet) - 1
            Dim StockID As String = GetDsValue(pDs14KitDet, "StockID", x)
            Dim QtyEachProduct As Decimal = Format2Value(GetDsValue(pDs14KitDet, "UseQty", x))
            Dim Quantity As Decimal = QtyEachProduct * pProcessQty
            If pAction = "A" Then QtyEachProduct += Format2Value(GetDsValue(pDs14KitDet, "WasteQty", x))

            If vppDefStockWHLocaForAssembly Then
                Call pGetDefaultWHLoca(StockID, pCompLocation, pCompStkLoca)
            End If

            If cls14Stock.m14StockOnhand_Exist(StockID, pCompLocation, pCompStkLoca) = False Then
                Call m14Assemble_AddStockOnHand(pCompLocation, pCompStkLoca, Quantity, StockID)
                Continue For
            End If

            Dim strSql As String = "UPDATE m14StockOnhand SET " &
                                   " ONHAND=ONHAND - @Qty, " &
                                   " isActivate = 1 ," &
                                   " LastAddEditDate=getdate(), " &
                                   " LastAddEditStaff=@LastAddEditStaff " &
                                   " WHERE StockID = @StockID " &
                                   " and LOCATION=@LOCATION " &
                                   " and STKLOCA=@STKLOCA "

            Try
                ' Establish Connection   
                Dim conn As New SqlConnection(vpConnStr)
                conn.Open()

                Dim dsFieldLength As DataSet = pGetTableFields("m14StockOnhand", vpConnStr)

                ' Create Command  
                Dim cmdSql As SqlCommand = conn.CreateCommand()
                cmdSql.CommandText = strSql

                ' Add Command Parameters 
                cmdSql.Parameters.Add(New SqlParameter("@StockID", SqlDbType.NVarChar))
                cmdSql.Parameters.Add(New SqlParameter("@LOCATION", SqlDbType.NVarChar))
                cmdSql.Parameters.Add(New SqlParameter("@Qty", SqlDbType.Decimal))
                cmdSql.Parameters.Add(New SqlParameter("@STKLOCA", SqlDbType.NVarChar))
                cmdSql.Parameters.Add(New SqlParameter("@LastAddEditStaff", SqlDbType.NVarChar))

                ' Set Parameter Values
                cmdSql.Parameters("@StockID").Value = StockID
                cmdSql.Parameters("@LOCATION").Value = pCompLocation
                cmdSql.Parameters("@STKLOCA").Value = pCompStkLoca

                cmdSql.Parameters("@Qty").Value = Quantity
                cmdSql.Parameters("@LastAddEditStaff").Value = Strings.Left(UCase(vpStaffId), pGetFieldLength(dsFieldLength, "LastAddEditStaff"))

                ' Execute Query
                cmdSql.ExecuteNonQuery()
                m14Assemble_UpdateComponentOnHand = True
                Call m14Stock_Onhand(StockID)

                ' Close Connection
                If (conn.State = ConnectionState.Open) Then
                    conn.Close()
                End If
            Catch ex As Exception
                MsgBox("<z14Stock.m14Assemble_UpdateComponentOnHand> " & ex.Message)
            End Try
        Next
    End Function

    Private Sub m14Assemble_AddStockOnHand(ByVal pLocation As String, ByVal pStkLoca As String, ByVal pQuantity As Decimal, ByVal pStockID As String)
        Dim strSql As String = "INSERT INTO m14StockOnhand (LOCATION,STKLOCA,STOCKID, ONHAND, COSTVALUE, EntryStaff, EntryDate, LastAddEditStaff, LastAddEditDate) VALUES(" &
                               "@LOCATION, @STKLOCA, @STOCKID, @ONHAND, @COSTVALUE, @EntryStaff, getdate(), @LastAddEditStaff, getdate())"

        Try
            ' Establish Connection   
            Dim conn As New SqlConnection(vpConnStr)
            conn.Open()

            Dim dsFieldLength As DataSet = pGetTableFields("m14StockOnhand", vpConnStr)

            ' Create Command  
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            ' Add Command Parameters 
            cmdSql.Parameters.Add(New SqlParameter("@LOCATION", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@STKLOCA", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@STOCKID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@ONHAND", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@COSTVALUE", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@EntryStaff", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@LastAddEditStaff", SqlDbType.NVarChar))

            ' Set Parameter Values
            cmdSql.Parameters("@LOCATION").Value = Strings.Left(pLocation, pGetFieldLength(dsFieldLength, "LOCATION"))
            cmdSql.Parameters("@STKLOCA").Value = Strings.Left(pStkLoca, pGetFieldLength(dsFieldLength, "STKLOCA"))
            cmdSql.Parameters("@STOCKID").Value = Strings.Left(pStockID, pGetFieldLength(dsFieldLength, "STOCKID"))
            cmdSql.Parameters("@ONHAND").Value = pQuantity
            cmdSql.Parameters("@COSTVALUE").Value = 0
            cmdSql.Parameters("@LastAddEditStaff").Value = Strings.Left(UCase(vpStaffId), pGetFieldLength(dsFieldLength, "LastAddEditStaff"))
            cmdSql.Parameters("@EntryStaff").Value = Strings.Left(UCase(vpStaffId), pGetFieldLength(dsFieldLength, "EntryStaff"))

            ' Execute Query
            cmdSql.ExecuteNonQuery()
            Call m14Stock_Onhand(pStockID)

            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        Catch ex As Exception
            MsgBox("<z14Stock.m14Assemble_AddStockOnHand> " & ex.Message)
        End Try
    End Sub

    Private Function m14Assemble_UpdateProductOnhand(ByVal pProductID As String, ByVal pProcessQty As Decimal, ByVal pCompLocation As String, ByVal pCompStkLoca As String,
                                                     ByVal pProductLocation As String, ByVal pProductStkLoca As String) As Boolean
        m14Assemble_UpdateProductOnhand = False

        If cls14Stock.m14StockOnhand_Exist(pProductID, pProductLocation, pProductStkLoca) = False Then
            Call m14Assemble_AddStockOnHand(pProductLocation, pProductStkLoca, pProcessQty, pProductID)
            Exit Function
        End If

        Dim strSql As String = "UPDATE m14StockOnhand SET " &
                                   " isActivate = 1 ,  ONHAND=ONHAND + @Qty " &
                                   " WHERE StockID = @StockID " &
                                   " and LOCATION=@LOCATION " &
                                   " and STKLOCA=@STKLOCA "

        Try
            ' Establish Connection   
            Dim conn As New SqlConnection(vpConnStr)
            conn.Open()

            ' Create Command  
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            ' Add Command Parameters 
            cmdSql.Parameters.Add(New SqlParameter("@StockID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@LOCATION", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@Qty", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@STKLOCA", SqlDbType.NVarChar))

            ' Set Parameter Values
            cmdSql.Parameters("@StockID").Value = pProductID
            cmdSql.Parameters("@LOCATION").Value = pProductLocation
            cmdSql.Parameters("@STKLOCA").Value = pProductStkLoca
            cmdSql.Parameters("@Qty").Value = pProcessQty

            ' Execute Query
            cmdSql.ExecuteNonQuery()
            m14Assemble_UpdateProductOnhand = True
            Call m14Stock_Onhand(pProductID)

            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        Catch ex As Exception
            MsgBox("<z14Stock.m14Assemble_UpdateProductOnhand> " & ex.Message)
        End Try

    End Function

    Private Function m14Assemble_UpdateComponentTrans(ByVal pDs14KitDet As DataSet, ByVal pProcessQty As Decimal, ByVal pCompLocation As String, ByVal pCompStkLoca As String,
                                                      ByVal pFinishDate As String, ByVal pWkOrder As String, ByVal pDocuID As String, ByVal pAction As String) As Boolean
        m14Assemble_UpdateComponentTrans = False

        Dim dsStckOnHand As DataSet
        Dim strQuery As String = "select AVGCOST from m14Stock where 1=1 "
        Dim strCond As String = ""

        For x As Integer = 0 To pDs14KitDet.Tables(0).Rows.Count - 1
            Dim strStockID As String = GetDsValue(pDs14KitDet, "StockID", x)
            Dim dblQty As Decimal = Format2Value(GetDsValue(pDs14KitDet, "UseQty", x))
            If pAction = "A" Then dblQty += Format2Value(GetDsValue(pDs14KitDet, "WasteQty", x))

            If vppDefStockWHLocaForAssembly Then
                Call pGetDefaultWHLoca(GetDsValue(pDs14KitDet, "StockID", x), pCompLocation, pCompLocation)
            End If

            strCond = " and STOCKID='" & cls00Regional.String_Filter(strStockID) & "' "

            dsStckOnHand = cls00Connection.getDataSet(strQuery + strCond)

            Call cls14StockTrans.m14Stock_AddStockTransaction(strStockID, pCompLocation, pCompLocation, "", pFinishDate, "ASBL",
                                                         "", "", "", "", dblQty * pProcessQty, 0, Format2Value(GetDsValue(dsStckOnHand, "AVGCOST")),
                                                         Format2Value(GetDsValue(dsStckOnHand, "AVGCOST")) * dblQty * pProcessQty,
                                                         0, 0, 0, pWkOrder, pDocuID, 0, 0, 0, "", UCase(vpStaffId))

            dsStckOnHand.Clear()
            dsStckOnHand.Dispose()
        Next
    End Function

    Private Function m14Assemble_UpdateProductTrans(ByVal pProductID As String, ByVal pProcessQty As Decimal, ByVal pProductLocation As String, ByVal pProductStkLoca As String,
                                                    ByVal pFinishDate As String, ByVal pWkOrder As String, ByVal pDocuID As String) As Boolean
        m14Assemble_UpdateProductTrans = False

        Dim dsStckOnHand As DataSet
        Dim strQuery As String = "select AVGCOST from m14Stock where 1=1 "
        Dim strCond As String = ""
        Dim strStockID As String = pProductID
        Dim dblQty As Integer = pProcessQty

        strCond = " and STOCKID='" & cls00Regional.String_Filter(strStockID) & "' "

        dsStckOnHand = cls00Connection.getDataSet(strQuery + strCond)
        Call cls14StockTrans.m14Stock_AddStockTransaction(strStockID, pProductLocation, pProductStkLoca, "", pFinishDate,
                                                     "ASBL", "", "", "", "", 0, dblQty, Format2Value(GetDsValue(dsStckOnHand, "AVGCOST")),
                                                     Format2Value(GetDsValue(dsStckOnHand, "AVGCOST")) * dblQty, 0, 0, 0, pWkOrder,
                                                     pDocuID, 0, 0, 0, "", UCase(vpStaffId))

        dsStckOnHand.Clear()
        dsStckOnHand.Dispose()

    End Function

    Private Function m14Assemble_UpdateKitTrans(ByVal pProductID As String, ByVal pProcessQty As Decimal, ByVal pFinishDate As String, ByVal pWkOrder As String,
                                                ByVal pDocuID As String) As Boolean
        m14Assemble_UpdateKitTrans = False

        Dim dsStckOnHand As DataSet
        Dim strQuery As String = "select AVGCOST from m14Stock where 1=1 "
        Dim strCond As String = ""

        Dim strStockID As String = pProductID
        Dim dblQty As Integer = pProcessQty

        strCond = " and STOCKID='" & cls00Regional.String_Filter(strStockID) & "' "

        dsStckOnHand = cls00Connection.getDataSet(strQuery + strCond)

        Dim strSql As String = "insert into m14KitTransaction(RefNo,StockID,Action1,Qty,TransDate,DocuID,WkOrder,TotalCost,StaffCode,EntryStaff,EntryDate,LastAddEditStaff,LastAddEditDate) values( " &
                               " @RefNo, @StockID, @Action1, @Qty, @TransDate, @DocuID, @WkOrder, @TotalCost, @StaffCode, @StaffCode, GetDate(), @StaffCode, GetDate())"

        Try
            ' Establish Connection   
            Dim conn As New SqlConnection(vpConnStr)
            conn.Open()

            Dim dsFieldLength As DataSet = pGetTableFields("m14KitTransaction", vpConnStr)

            ' Create Command  
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            ' Add Command Parameters 
            cmdSql.Parameters.Add(New SqlParameter("@RefNo", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@StockID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@TransDate", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@Action1", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@Qty", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@WkOrder", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@TotalCost", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@StaffCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@DocuID", SqlDbType.NVarChar))

            ' Set Parameter Values
            cmdSql.Parameters("@RefNo").Value = Strings.Left(cls00DocControl.DocControl_Add("ASBY", 6, cls00Regional.Period_SetNow), pGetFieldLength(dsFieldLength, "RefNo"))
            cmdSql.Parameters("@StockID").Value = Strings.Left(pProductID, pGetFieldLength(dsFieldLength, "StockID"))
            cmdSql.Parameters("@TransDate").Value = IIf(IsDate(pFinishDate), pFinishDate, DBNull.Value)
            cmdSql.Parameters("@Action1").Value = Strings.Left("ASSEMBLE", pGetFieldLength(dsFieldLength, "Action1"))
            cmdSql.Parameters("@Qty").Value = dblQty
            cmdSql.Parameters("@WkOrder").Value = Strings.Left(pWkOrder, pGetFieldLength(dsFieldLength, "WkOrder"))
            cmdSql.Parameters("@TotalCost").Value = Val(Format2Value(GetDsValue(dsStckOnHand, "AVGCOST"))) * dblQty
            cmdSql.Parameters("@StaffCode").Value = Strings.Left(UCase(vpStaffId), pGetFieldLength(dsFieldLength, "StaffCode"))
            cmdSql.Parameters("@DocuID").Value = Strings.Left(pDocuID, pGetFieldLength(dsFieldLength, "DocuID"))


            ' Execute Query
            cmdSql.ExecuteNonQuery()
            m14Assemble_UpdateKitTrans = True

            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        Catch ex As Exception
            MsgBox("<z14Stock.m14Assemble_UpdateKitTrans> " & ex.Message)
        End Try

    End Function

    Public Function m14Assemble_VerifyDisassemble(ByVal pProductID As String, ByVal pProcessQty As Decimal, ByVal pProductLocation As String, ByVal pProductStkLoca As String) As Boolean
        m14Assemble_VerifyDisassemble = False

        Dim dsStckOnHand As DataSet = cls00Connection.getDataSet("SELECT ONHAND FROM m14StockOnhand WHERE STOCKID='" & cls00Regional.String_Filter(pProductID) & "' " &
                                                                 "And Location='" & cls00Regional.String_Filter(pProductLocation) & "' " &
                                                                 "And StkLoca='" & cls00Regional.String_Filter(pProductStkLoca) & "' ")

        If dsStckOnHand.Tables(0).Rows.Count > 1 Then
            MsgBox("Duplicate Product ID [" & pProductID & "]  in the same stock location")
            Exit Function
        ElseIf dsStckOnHand.Tables(0).Rows.Count = 0 Then
            MsgBox("The Product ID [" & pProductID & "] in the stock location [" & pProductLocation & "] does not exist")
            Exit Function
        End If

        If Format2Value(GetDsValue(dsStckOnHand, "ONHAND")) < pProcessQty Then
            MsgBox("Product ID [" & pProductID & "] quantity not enough")
            Exit Function
        End If

        dsStckOnHand.Clear()
        dsStckOnHand.Dispose()

        m14Assemble_VerifyDisassemble = True

    End Function

    Public Sub m14Assemble_DoDisassemble(ByVal pCode As Decimal, ByVal pProcessQty As Decimal, ByVal pCompLocation As String, ByVal pCompStkLoca As String,
                                         ByVal pProductLocation As String, ByVal pProductStkLoca As String, ByVal pFinishDate As String)


        Dim ds14KitAssembly As DataSet = cls00Connection.getDataSet("SELECT IsNull(Qty, 0)-IsNull(QtyFinished, 0) As BalQty, * FROM m14KitAssembly WHERE Code=" & pCode)
        If RowCount(ds14KitAssembly) > 0 Then

            Dim ProductID As String = GetDsValue(ds14KitAssembly, "StockID")
            Dim WkOrder As String = GetDsValue(ds14KitAssembly, "WkOrder")
            Dim DocuID As String = GetDsValue(ds14KitAssembly, "DocuID")
            Dim ds14KitDet As DataSet = cls00Connection.getDataSet("SELECT * FROM m14KitDet WHERE DocuID='" & cls00Regional.String_Filter(DocuID) & "'")

            pProcessQty = -pProcessQty

            Call m14Assemble_UpdateComponentOnHand(ds14KitDet, pProcessQty, pCompLocation, pCompStkLoca, "D")
            Call m14Assemble_UpdateProductOnhand(ProductID, pProcessQty, pCompLocation, pCompStkLoca, pProductLocation, pProductStkLoca)
            Call m14Assemble_UpdateComponentTrans(ds14KitDet, pProcessQty, pCompLocation, pCompStkLoca, pFinishDate, WkOrder, DocuID, "D")
            Call m14Assemble_UpdateProductTrans(ProductID, pProcessQty, pProductLocation, pProductStkLoca, pFinishDate, WkOrder, DocuID)
            Call m14Assemble_UpdateKitTrans(ProductID, pProcessQty, pFinishDate, WkOrder, DocuID)

            MsgBox("Product ID: " & ProductID & Chr(13) & Chr(13) &
                   "Total Quantity: " & pProcessQty & Chr(13) & Chr(13) &
                   "Had Been Disassembled." & Chr(13) & Chr(13) &
                   "Process Done", vbInformation)

            cls00Connection.UpdateData("UPDATE m14KitAssembly SET QtyFinished = (SELECT ISNULL(SUM(Qty),0) FROM m14KitTransaction WHERE WkOrder='" & cls00Regional.String_Filter(WkOrder) &
                                       "' AND StockID='" & cls00Regional.String_Filter(ProductID) & "') WHERE Code = " & pCode)

            cls00Connection.UpdateData("UPDATE m14KitAssembly SET Status = 'C' WHERE Qty=QtyFinished And Code = " & pCode)

        End If

        ds14KitAssembly.Clear()
        ds14KitAssembly.Dispose()

    End Sub

#End Region

#Region "DOCUMENT REVISION LOG"

    Public Sub m14SupplierConfirmation_InsertPoDetRevLog(ByVal ConfirmationNo As String, ByVal pSubCode As String, ByVal pRefType As String,
                                       ByVal pDescription As String, ByVal pCurrency As String, ByVal pQuantityOrder As Decimal,
                                       ByVal pUnitOriginal As Decimal, ByVal pAction As String, ByVal pRefSqlCode As Decimal,
                                                         ByVal pOrigRefType As String, ByVal pReplaceQuantity As Integer)
        Dim Revision As Integer = m14SupplierConfirmation_GetPoCurrentRev(ConfirmationNo)
        Dim SubRevision As Integer = m14SupplierConfirmation_GetPoMaxSubRevision(ConfirmationNo) + 1

        Dim initSqlCode As Integer = cls00Common.InitSqlCode("m14SupplierConfirmDet_REV", "ConfirmationNo", "SubRevStaff", vpStaffId, vpConnStr)
        If DBSetNull2Zero("m14SupplierConfirmDet_REV", "Code", initSqlCode) = False Then MsgBox("SET NUMBERIC ERROR !")

        Dim conn As New SqlConnection(vpConnStr)

        Try
            Dim strSql As String = " UPDATE m14SupplierConfirmDet_REV SET " &
                                    " ConfirmationNo =@ConfirmationNo, " &
                                    " SubCode =@SubCode, " &
                                    " StockID =@StockID, " &
                                    " Description =@Description, " &
                                    " Currency =@Currency, " &
                                    " QuantityOrder =@QuantityOrder, " &
                                    " UnitOriginal =@UnitOriginal, " &
                                    " Action =@Action, " &
                                    " RefSqlCode =@RefSqlCode, " &
                                    " Revision =@Revision, " &
                                    " SubRevision =@SubRevision, " &
                                    " SubRevDate =GetDate(), " &
                                    " SubRevStaff =@SubRevStaff, " &
                                    " OrigStockID =@OrigStockID " &
                                    " WHERE Code =@Code "

            ' Establish Connection
            conn.Open()

            Dim dsFieldLength As New DataSet
            dsFieldLength = pGetTableFields("m14SupplierConfirmDet_REV", vpConnStr)


            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            ' Add Parameters
            cmdSql.Parameters.Add(New SqlParameter("@ConfirmationNo", SqlDbType.NVarChar)).Value = Strings.Left(ConfirmationNo, pGetFieldLength(dsFieldLength, "ConfirmationNo"))
            cmdSql.Parameters.Add(New SqlParameter("@SubCode", SqlDbType.NVarChar)).Value = Strings.Left(pSubCode, pGetFieldLength(dsFieldLength, "SubCode"))
            cmdSql.Parameters.Add(New SqlParameter("@StockID", SqlDbType.NVarChar)).Value = Strings.Left(pRefType, pGetFieldLength(dsFieldLength, "StockID"))
            cmdSql.Parameters.Add(New SqlParameter("@Description", SqlDbType.NVarChar)).Value = Strings.Left(pDescription, pGetFieldLength(dsFieldLength, "Description"))
            cmdSql.Parameters.Add(New SqlParameter("@Currency", SqlDbType.NVarChar)).Value = Strings.Left(pCurrency, pGetFieldLength(dsFieldLength, "Currency"))
            If pAction = "REPLACEADD" Then
                pQuantityOrder = pReplaceQuantity
            End If
            cmdSql.Parameters.Add(New SqlParameter("@QuantityOrder", SqlDbType.NVarChar)).Value = pQuantityOrder
            cmdSql.Parameters.Add(New SqlParameter("@UnitOriginal", SqlDbType.NVarChar)).Value = pUnitOriginal
            cmdSql.Parameters.Add(New SqlParameter("@Action", SqlDbType.NVarChar)).Value = Strings.Left(pAction, pGetFieldLength(dsFieldLength, "Action"))
            cmdSql.Parameters.Add(New SqlParameter("@RefSqlCode", SqlDbType.Decimal)).Value = pRefSqlCode
            cmdSql.Parameters.Add(New SqlParameter("@Revision", SqlDbType.Decimal)).Value = Revision
            cmdSql.Parameters.Add(New SqlParameter("@SubRevision", SqlDbType.Decimal)).Value = SubRevision
            cmdSql.Parameters.Add(New SqlParameter("@SubRevStaff", SqlDbType.NVarChar)).Value = Strings.Left(vpStaffId, pGetFieldLength(dsFieldLength, "Description"))
            cmdSql.Parameters.Add(New SqlParameter("@OrigStockID", SqlDbType.NVarChar)).Value = Strings.Left(pOrigRefType, pGetFieldLength(dsFieldLength, "OrigStockID"))
            cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal)).Value = initSqlCode

            ' Execute Query
            cmdSql.ExecuteNonQuery()
            Call cls00Common.pProcessNullFields("m14SupplierConfirmDet_REV", vpConnStr, "code=" & initSqlCode)
        Catch ex As Exception
            MsgBox("<z14Stock.m14SupplierConfirmation_InsertPoDetRevLog> " & ex.Message)
        Finally
            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        End Try
    End Sub

    Public Function m14SupplierConfirmation_GetPoMaxSubRevision(ByVal pPoNumber As String) As Integer
        m14SupplierConfirmation_GetPoMaxSubRevision = 0
        Try
            Dim dsPoRev As DataSet = cls00Connection.getDataSet("SELECT Max(SubRevision) As MaxSubRevision FROM m14SupplierConfirmDet_REV WHERE ConfirmationNo='" & cls00Regional.String_Filter(pPoNumber) & "'")
            If RowCount(dsPoRev) > 0 Then
                m14SupplierConfirmation_GetPoMaxSubRevision = Val(GetDsValue(dsPoRev, "MaxSubRevision"))
            End If
            dsPoRev.Clear()
            dsPoRev.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14SupplierConfirmation_GetPoMaxSubRevision>" & ex.Message)
        End Try
    End Function

    Public Function m14SupplierConfirmation_PoDetRevExists(ByVal pRefSqlCode As Integer) As Boolean
        m14SupplierConfirmation_PoDetRevExists = False
        Try
            Dim dsPoRev As DataSet = cls00Connection.getDataSet("SELECT * FROM m14SupplierConfirmDet_REV WHERE RefSqlCode=" & pRefSqlCode)
            If RowCount(dsPoRev) > 0 Then
                m14SupplierConfirmation_PoDetRevExists = True
            End If
            dsPoRev.Clear()
            dsPoRev.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14SupplierConfirmation_PoDetRevExists>" & ex.Message)
        End Try
    End Function

    Public Function m14SupplierConfirmation_GetPoCurrentRev(ByVal pPoNumber As String) As Integer
        m14SupplierConfirmation_GetPoCurrentRev = 0
        Try
            Dim dsPoRev As DataSet = cls00Connection.getDataSet("SELECT Max(Revision) As MaxRevision FROM m14SupplierConfirm_REV WHERE ConfirmationNo='" & cls00Regional.String_Filter(pPoNumber) & "'")
            If RowCount(dsPoRev) > 0 AndAlso Val(GetDsValue(dsPoRev, "MaxRevision")) > 0 Then
                m14SupplierConfirmation_GetPoCurrentRev = Val(GetDsValue(dsPoRev, "MaxRevision"))
            Else
                m14SupplierConfirmation_GenPoNextRev(pPoNumber)
                m14SupplierConfirmation_GetPoCurrentRev = 1
            End If
            dsPoRev.Clear()
            dsPoRev.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14SupplierConfirmation_GetPoCurrentRev>" & ex.Message)
        End Try
    End Function

    Public Sub m14SupplierConfirmation_GenPoNextRev(ByVal pPoNumber As String)
        Try
            Dim dsPoRev As DataSet = cls00Connection.getDataSet("SELECT Max(Revision) As MaxRevision FROM m14SupplierConfirm_REV WHERE ConfirmationNo='" & cls00Regional.String_Filter(pPoNumber) & "'")
            If RowCount(dsPoRev) > 0 Then
                cls00Connection.UpdateData("INSERT INTO m14SupplierConfirm_REV(ConfirmationNo, Revision, RevDate, RevStaff) Values('" & cls00Regional.String_Filter(pPoNumber) & "', " & (Val(GetDsValue(dsPoRev, "MaxRevision")) + 1) & ", GetDate(), '" & cls00Regional.String_Filter(vpStaffId) & "')")
            Else
                cls00Connection.UpdateData("INSERT INTO m14SupplierConfirm_REV(ConfirmationNo, Revision, RevDate, RevStaff) Values('" & cls00Regional.String_Filter(pPoNumber) & "', 1, GetDate(), '" & cls00Regional.String_Filter(vpStaffId) & "')")
            End If
            dsPoRev.Clear()
            dsPoRev.Dispose()
        Catch ex As Exception
            MsgBox("<z14Stock.m14SupplierConfirmation_GenPoNextRev>" & ex.Message)
        End Try
    End Sub

    Public Sub pInsertPoRevLog(ByVal pAction As String, ByVal pCode As Integer, ByVal pReplaceQuantity As Integer)
        If vpMod0732 And vppPoDocumentRevLog Then
            Dim dsPoDet As DataSet = cls00Connection.getDataSet("SELECT * FROM m14SupplierConfirmDet WHERE Code=" & pCode)
            If RowCount(dsPoDet) > 0 Then
                m14SupplierConfirmation_InsertPoDetRevLog(GetDsValue(dsPoDet, "ConfirmationNo"), GetDsValue(dsPoDet, "SubCode"), GetDsValue(dsPoDet, "StockID"),
                                                 GetDsValue(dsPoDet, "Descrip1"), GetDsValue(dsPoDet, "Curr"), Val(GetDsValue(dsPoDet, "Qty")),
                                                          Val(GetDsValue(dsPoDet, "OUnitPr")), pAction, pCode, GetDsValue(dsPoDet, "OrigStockID"), pReplaceQuantity)
            End If
            dsPoDet.Clear()
            dsPoDet.Dispose()
        End If
    End Sub

#End Region
End Class
