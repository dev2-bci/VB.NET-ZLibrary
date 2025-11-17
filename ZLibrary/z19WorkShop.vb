Imports ZSelection

Public Class z19WorkShop
    'finish
    Public Function m19VehInfo_InitSqlCode(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        m19VehInfo_InitSqlCode = 0

        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", vpConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",RegNo) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ','" & Strings.Left(New Random().Next, 9) & "')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            m19VehInfo_InitSqlCode = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z19WorkShop.m19VehInfo_InitSqlCode> " & ex.Message)
        End Try
    End Function
    'finish
    Public Function RECOMPUTE_WORKSHOP_WORKORDER(ByVal WorkOrderID As String) As Boolean
        RECOMPUTE_WORKSHOP_WORKORDER = False
        If WorkOrderID = "" Then Exit Function
        Dim dswo As New DataSet
        dswo = cls00Connection.getDataSet("select * from m19WorkOrder where workorderid='" & cls00Regional.String_Filter(WorkOrderID) & "'")
        If RowCount(dswo) <= 0 Then
            Exit Function
        End If

        Dim dscmpl As New DataSet
        dscmpl = cls00Connection.getDataSet("select * from m19WOserviceCompl where workorderid='" & cls00Regional.String_Filter(WorkOrderID) & "'")
        If RowCount(dswo) > 0 Then
            For a = 0 To RowCount(dscmpl) - 1
                If GetDsValue(dscmpl, "Status", a) <> "C" Then
                    Dim dssum As New DataSet, X As Double = 0, Y As Double = 0
                    dssum = New DataSet
                    dssum = cls00Connection.getDataSet("select  SUM(TotalValue) AS X, SUM(AgreedTotalValue) AS Y   from m19VehLabourPart where workorderid='" & cls00Regional.String_Filter(WorkOrderID) & "' and WOSERVICECOMPLSQLCODE=" & Val(GetDsValue(dscmpl, "CODE", a)))
                    If RowCount(dssum) > 0 Then
                        X = Val(GetDsValue(dssum, "X"))
                        Y = Val(GetDsValue(dssum, "Y"))
                    End If
                    cls00Connection.UpdateData("UPDATE m19WOserviceCompl SET QUOTEDAMT=" & X & ",Agreedvalue=" & Y & "  WHERE CODE=" & Val(GetDsValue(dscmpl, "CODE", a)))
                    dssum.Clear()
                End If
            Next a
        End If
        dscmpl.Clear()
        Dim XX As Double = 0, YY As Double = 0, ZZ As Double = 0
        dscmpl = cls00Connection.getDataSet("select SUM(QUOTEDAMT) AS X,SUM(Agreedvalue) AS Y,SUM(EstCharges) AS Z from m19WOserviceCompl where workorderid='" & cls00Regional.String_Filter(WorkOrderID) & "'")
        If RowCount(dscmpl) > 0 Then
            XX = Val(GetDsValue(dscmpl, "X"))
            YY = Val(GetDsValue(dscmpl, "Y"))
            ZZ = Val(GetDsValue(dscmpl, "Z"))
        End If
        m19WorkOrder_RecalBilledValue(Val(GetDsValue(dswo, "CODE")))
        cls00Connection.UpdateData("UPDATE m19WorkOrder SET QuoteAmt=" & XX & ",AgreedValue=" & YY & ",EstCharges=" & ZZ & " WHERE CODE=" & Val(GetDsValue(dswo, "CODE")))
        cls00Connection.UpdateData("UPDATE m19WorkOrder SET BillStatus='Y' WHERE AgreedValue=billedvalue And billedvalue<>0 And CODE=" & Val(GetDsValue(dswo, "CODE")))
        dswo.Clear() : dswo.Dispose()
        RECOMPUTE_WORKSHOP_WORKORDER = True
    End Function
    'finish
    Public Sub m19WorkOrder_RecalBilledValue(ByVal pCode As String)
        Dim dsTemp As New DataSet
        dsTemp = cls00Connection.getDataSet("SELECT * FROM m19WorkOrder WHERE Code=" & pCode)
        If RowCount(dsTemp) <= 0 Then Exit Sub
        Try

            Dim ds As New DataSet, BilledValue As Double = 0
            ds = cls00Connection.getDataSet("select sum(ValueBase) as billedsum from m02sales where ReferenceOUR='" & cls00Regional.String_Filter(GetDsValue(dsTemp, "workorderid")) & "' and poststatus='P' ")
            If RowCount(ds) > 0 Then
                BilledValue = Val(GetDsValue(ds, "billedsum"))
            End If
            cls00Connection.UpdateData("Update m19WorkOrder set BilledValue=" & BilledValue & " where code=" & pCode)
            ds.Clear()

            Dim dsWorkshopSettings As New DataSet
            dsWorkshopSettings = cls00Connection.getDataSet("SELECT TOP 1 * FROM m19Setup ")
            Dim vGenInvLumpSum As Boolean = IIf(GetDsValue(dsWorkshopSettings, "GenInvLumpSum") <> "", GetDsValue(dsWorkshopSettings, "GenInvLumpSum"), False)
            Dim vGenInvBreakDown As Boolean = IIf(GetDsValue(dsWorkshopSettings, "GenInvBreakDown") <> "", GetDsValue(dsWorkshopSettings, "GenInvBreakDown"), False)

            Dim DSserviceCompl As New DataSet
            DSserviceCompl = cls00Connection.getDataSet("SELECT * FROM m19WOserviceCompl  WHERE WorkOrderID = '" & cls00Regional.String_Filter(GetDsValue(dsTemp, "workorderid")) & "'")
            For I = 0 To RowCount(DSserviceCompl) - 1
                ds = New DataSet
                'lumpsum method
                If vGenInvLumpSum = True Then
                    ds = cls00Connection.getDataSet("select SUM(A.ValueBase) AS SUMValueBase,SUM(A.GstBase) AS SUMGstBase,SUM(A.AppliedBase) AS SUMAppliedBase from m02salesdet A ,m02sales B where A.VOUCHERNUMBER=B.VOUCHERNUMBER and B.POSTSTATUS='P' AND A.REFTYPE='" & cls00Regional.String_Filter(GetDsValue(dsTemp, "workorderid")) & "' AND A.Itemcode='" & cls00Regional.String_Filter(GetDsValue(DSserviceCompl, "code", I)) & "'")

                    'BreakDown method
                ElseIf vGenInvBreakDown = True Then
                    ds = cls00Connection.getDataSet("select SUM(A.ValueBase) AS SUMValueBase,SUM(A.GstBase) AS SUMGstBase,SUM(A.AppliedBase) AS SUMAppliedBase from m02salesdet A ,m02sales B where A.VOUCHERNUMBER=B.VOUCHERNUMBER and B.POSTSTATUS='P' AND A.ITEMSUBCODE='" & cls00Regional.String_Filter(GetDsValue(DSserviceCompl, "code", I)) & "'")
                End If
                'ds = cls00Connection.getDataSet("select SUM(A.ValueBase) AS SUMValueBase,SUM(A.GstBase) AS SUMGstBase,SUM(A.AppliedBase) AS SUMAppliedBase from m02salesdet A ,m02sales B where A.VOUCHERNUMBER=B.VOUCHERNUMBER and B.POSTSTATUS='P' AND A.REFTYPE='" & cls00Regional.String_Filter(GetDsValue(dsTemp, "workorderid")) & "' AND A.Itemcode='" & cls00Regional.String_Filter(GetDsValue(DSserviceCompl, "code", I)) & "'")
                If RowCount(ds) > 0 Then
                    Dim UP As String = "UPDATE m19WOserviceCompl SET BilledValue=" & Val(GetDsValue(ds, "SUMValueBase")) & ",BilledGst=" & Val(GetDsValue(ds, "SUMGstBase")) & ",BilledTotal=" & Val(GetDsValue(ds, "SUMAppliedBase")) & "  WHERE CODE=" & GetDsValue(DSserviceCompl, "code", I)
                    cls00Connection.UpdateData(UP)
                End If
                ds.Clear()
            Next I
            DSserviceCompl.Clear()
            DSserviceCompl.Dispose()
            ds.Clear()
            ds.Dispose()
            cls00Regional.ClearAllSearchItems()
        Catch ex As Exception
            Throw ex
        Finally
            dsTemp.Clear()
            dsTemp.Dispose()
        End Try
    End Sub


    Function Labour_Exist(ByVal vRefType As String) As Boolean
        '[jiancheng] 20130916 ST201309-127
        Labour_Exist = False
        Dim vDs19LabourSel As New DataSet

        Try
            vDs19LabourSel = cls00Connection.getDataSet("select 1 from m19LabourMaster where LabourID='" & cls00Regional.String_Filter(vRefType) & "'")

            If vDs19LabourSel.Tables(0).Rows.Count <= 0 Then
                Labour_Exist = False
            Else
                Labour_Exist = True
            End If

            vDs19LabourSel.Clear()
            vDs19LabourSel.Dispose()
        Catch ex As Exception
            MsgBox("<z19WorkShop.Labour_Exist> " & ex.Message)
        End Try
    End Function

    Friend Function WOAvgCostUpdate(ByVal pRefSQLCode As String, Optional ByVal pSubCode As String = "WOST','DIST") As Boolean
        WOAvgCostUpdate = False
        Try
            Dim strSql As String = "UPDATE m19VehLabourPart SET Quantity = QuantityOrder, AvgCost = UnitOriginal, CostValue = QuantityOrder * UnitOriginal " &
                            " FROM m19VehLabourPart A JOIN m02PoDet B ON A.code = B.RefSQLCode AND B.Source = 'WO' AND B.RefSQLCode = '" & pRefSQLCode & "' AND B.SubCode IN ('" & pSubCode & "');"
            cls00Connection.UpdateData(strSql)
            WOAvgCostUpdate = True
        Catch ex As Exception
            MsgBox("<z19WorkShop.WOAvgCostUpdate> " & ex.Message)
        End Try
    End Function

    Public Function m19WorkShop_Update_CheckErrorTrueQty(ByVal pWorkOrderID As String, pServiceSQLID As String) As Boolean
        m19WorkShop_Update_CheckErrorTrueQty = False
        Try

            Dim sqlchk As String = "Select  Reference  From (
                                            Select SUM(A.Quantity) Quantity , A.Reference  , A.Location , A.StkLoca  FROM m19VehLabourPart  A
                                            Inner  Join  m14Location B on 
                                            A.Location = B.Location 
                                            WHERE WorkOrderID = '" & pWorkOrderID & "'  and  B.chkWONoQty =1 and Type = 'STCK'  And A.Status='O'
                                            And WOServiceComplSqlCode ='" & pServiceSQLID & "'  Group By A. Reference , A.Location , A.StkLoca 
                                                       )  as workshop
                                        Inner Join m14StockOnhand C on 
                                        workshop.Reference = C.StockID and workshop.Location = C.Location And workshop.StkLoca = C.StkLoca 
                                        Where workshop.Quantity > C.Onhand "

            Using dschk = cls00Connection.getDataSet(sqlchk)
                If RowCount(dschk) > 0 Then

                    Using f00PromptWithText As New f00PromptWithText
                        f00PromptWithText.lblTitle.Text = "Insufficient Stock:"
                        Dim lsInsufficientStock = (From r In dschk.Tables(0).AsEnumerable() Select r.Field(Of String)("Reference")).ToList
                        f00PromptWithText.txtText.Text = String.Join(vbCrLf, lsInsufficientStock)
                        f00PromptWithText.ShowDialog()
                    End Using

                    Exit Function
                End If
            End Using


            'Loop toooooooo slow
            '            Dim strSql As String
            '            Dim dsVehLabourPart As New DataSet
            '            Dim dsVehLabourPartItem As New DataSet

            '            strSql = "SELECT * FROM m19VehLabourPart WHERE WorkOrderID = '" & cls00Regional.String_Filter(pWorkOrderID) & "'
            'AND WOServiceComplSqlCode ='" & cls00Regional.String_Filter(pServiceSQLID) & "'"
            '            dsVehLabourPart = cls00Connection.getDataSet(strSql)
            '            For i = 0 To RowCount(dsVehLabourPart) - 1
            '                If GetDsValue(dsVehLabourPart, "Type", i) <> "STCK" Then Continue For
            '                Dim dsTemp As New DataSet
            '                dsTemp = cls00Connection.getDataSet("SELECT chkWONoQty FROM m14location WHERE Location='" & GetDsValue(dsVehLabourPart, "Location", i) & "'")
            '                If RowCount(dsTemp) > 0 Then
            '                    If CBool(IIf(GetDsValue(dsTemp, "chkWONoQty") = "", False, GetDsValue(dsTemp, "chkWONoQty"))) Then
            '                        If StockManualCost(GetDsValue(dsVehLabourPart, "Reference", i)) <> "Y" And ISSTOCK(GetDsValue(dsVehLabourPart, "Reference", i)) <> "N" Then
            '                            strSql = "SELECT OnHand FROM m14StockOnhand WHERE STOCKID = '" & GetDsValue(dsVehLabourPart, "Reference", i) & "' AND Location='" & GetDsValue(dsVehLabourPart, "Location", i) & "' AND StkLoca='" & GetDsValue(dsVehLabourPart, "StkLoca", i) & "' "
            '                            dsVehLabourPartItem = cls00Connection.getDataSet(strSql)
            '                            If RowCount(dsVehLabourPartItem) = 0 Then
            '                                m19WorkShop_Update_CheckErrorTrueQty = True
            '                                cls00Connection.UpdateData("UPDATE m19VehLabourPart Status='P', UpdateReverseDate = GETDATE() WHERE Code=" & Val(GetDsValue(dsVehLabourPart, "Code", i)))
            '                            Else
            '                                If Val(GetDsValue(dsVehLabourPartItem, "OnHand")) - Val(AllQty(GetDsValue(dsVehLabourPart, "Reference", i), pWorkOrderID, GetDsValue(dsVehLabourPart, "Location", i), GetDsValue(dsVehLabourPart, "StkLoca", i))) < 0 Then
            '                                    m19WorkShop_Update_CheckErrorTrueQty = True
            '                                    cls00Connection.UpdateData("UPDATE m19VehLabourPart SET Status='O', UpdateReverseDate = GETDATE() WHERE Code=" & Val(GetDsValue(dsVehLabourPart, "Code", i)))
            '                                End If
            '                            End If
            '                        End If
            '                    End If
            '                End If
            '                dsTemp.Clear()
            '                dsTemp.Dispose()
            '            Next i
            '            dsVehLabourPart.Clear()
            '            dsVehLabourPart.Dispose()

            '            dsVehLabourPartItem.Clear()
            '            dsVehLabourPartItem.Dispose()

            m19WorkShop_Update_CheckErrorTrueQty = True
        Catch ex As Exception
            MsgBox("<z19WorkShop.m19WorkShop_Update_CheckErrorTrueQty> " & ex.Message)
        End Try
    End Function

    Public Function StockManualCost(ByVal stockid As String) As String
        Try
            If stockid = "" Then StockManualCost = "" : Exit Function
            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("select ManualSlsCost from m14stock where stockid='" & cls00Regional.String_Filter(stockid) & "'")
            If RowCount(dsTemp) > 0 Then
                StockManualCost = GetDsValue(dsTemp, "ManualSlsCost")
            Else
                StockManualCost = ""
            End If
            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            StockManualCost = ""
            MsgBox("<z19WorkShop.StockManualCost> " & ex.Message)
        End Try
    End Function

    Private Function ISSTOCK(ByVal stockid As String) As String
        Try
            If stockid = "" Then ISSTOCK = "" : Exit Function
            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("select isstock from m14stock where stockid='" & cls00Regional.String_Filter(stockid) & "'")
            If RowCount(dsTemp) > 0 Then
                ISSTOCK = GetDsValue(dsTemp, "ISSTOCK")
            Else
                ISSTOCK = ""
            End If
            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            ISSTOCK = ""
            MsgBox("<z19WorkShop.ISSTOCK> " & ex.Message)
        End Try
    End Function

    Private Function AllQty(ByVal stockid As String, ByVal WorkOrderID As String, ByVal Location As String, ByVal stkloca As String) As Double
        AllQty = 0
        Try
            If stockid = "" Or WorkOrderID = "" Or Location = "" Then AllQty = 0 : Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT SUM(Quantity) AS SUMQTY FROM m19VehLabourPart WHERE WorkOrderID='" & cls00Regional.String_Filter(WorkOrderID) & "'  and Reference='" & cls00Regional.String_Filter(stockid) & "' and location='" & cls00Regional.String_Filter(Location) & "' and stkloca='" & cls00Regional.String_Filter(stkloca) & "'")
            If RowCount(dsTemp) > 0 Then
                AllQty = Val(GetDsValue(dsTemp, "SUMQTY"))
            Else
                AllQty = 0
            End If
            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z19WorkShop.AllQty> " & ex.Message)
        End Try
    End Function

End Class
