'Imports System.Drawing
Public Class z26Clinic
    'Friend TextToBePrinted As String
    Public Sub m26Clinic_MediDispense(ByVal pRsHeader As DataSet, ByVal pRsDetail As DataSet, ByVal I As Integer, ByVal pAction As String)
        Try
            Dim vSql As String, vRsTemp As New DataSet, LNtrid As Double = 0
            With pRsDetail
                If pAction = "U" Then
                    Dim vDocRef As String
                    vDocRef = cls00DocControl.DocControl_Add("STRN", 4, Format(Now, "yyyyMM"))
                    'Reduce OnHand and CostValue

                    Dim DsR As New DataSet, LCostValue As Double = 0, LQuantity As Double = 0, LAvgCost As Double = 0

                    LAvgCost = cls14Stock.m14Stock_AvgCost(GetDsValue(pRsDetail, "STOCKID", I))
                    LQuantity = Val(GetDsValue(pRsDetail, "QTY", I))

                    Dim dsStock As New DataSet
                    dsStock = cls00Connection.getDataSet("select ONHAND,COSTVALUE,AVGCOST from m14stock where STOCKID='" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "STOCKID", I)) & "'")
                    If RowCount(dsStock) > 0 Then
                        If GetDsValue(dsStock, "ONHAND") = 0 Then
                            LCostValue = 0
                        Else
                            LCostValue = (Val(GetDsValue(dsStock, "COSTVALUE")) / Val(GetDsValue(dsStock, "ONHAND"))) * LQuantity
                        End If
                        LAvgCost = Val(GetDsValue(dsStock, "AVGCOST"))
                    Else
                        Exit Sub
                    End If
                    Dim LNavgCost As Decimal
                    LNavgCost = cls14Stock.m14Stock_AvgCost(Trim$(GetDsValue(pRsDetail, "STOCKID", I)))
                    Call cls14Stock.m14StockLocation_OnHand(GetDsValue(pRsDetail, "STOCKID", I), GetDsValue(pRsDetail, "LOCATION"), GetDsValue(pRsDetail, "StkLoca"),
                        -LCostValue, -LQuantity, New DataSet, False, , , GetDsValue(pRsHeader, "VisitDate"))

                    'ST0909-12 Get AvgCost & AvgCost_NoACM to store into m14StockTrans by Amend vSql on "Insert Transaction" command below
                    Dim LNqtyBal As Double, LNavgCost_NoACM As Double

                    LNqtyBal = cls14Stock.m14Stock_Onhand(Trim$(GetDsValue(pRsDetail, "STOCKID", I)))

                    LNavgCost_NoACM = cls14Stock.m14Stock_AvgCost_NoACM(Trim$(GetDsValue(pRsDetail, "STOCKID", I)))

                    'Insert Transaction
                    Call cls14StockTrans.m14Stock_AddStockTransaction(GetDsValue(pRsDetail, "STOCKID", I), GetDsValue(pRsDetail, "LOCATION"), GetDsValue(pRsDetail, "StkLoca"),
                                                      "", GetDsValue(pRsHeader, "VisitDate"), "CLDS", "", "PERSON", GetDsValue(pRsHeader, "PATIENTID"),
                                                      GetDsValue(pRsHeader, "PATIENTNAME"), Val(GetDsValue(pRsDetail, "QTY", I)), 0, LAvgCost, LCostValue, 0,
                                                      Val(GetDsValue(pRsDetail, "UNITPRICE", I)), 0, GetDsValue(pRsHeader, "CODE"), vDocRef, LNqtyBal,
                                                      LNavgCost, LNavgCost_NoACM, "", GetDsValue(pRsHeader, "STAFFID"))
                Else 'Reverse
                    'ADD OnHand and CostValue

                    Dim DsR As New DataSet, LCostValue As Double = 0, LQuantity As Double = 0, LAvgCost As Double = 0

                    LAvgCost = cls14Stock.m14Stock_AvgCost(GetDsValue(pRsDetail, "STOCKID", I))
                    LQuantity = Val(GetDsValue(pRsDetail, "QTY", I))

                    Dim dsStock As New DataSet
                    dsStock = cls00Connection.getDataSet("select ONHAND,COSTVALUE,AVGCOST from m14stock where STOCKID='" & cls00Regional.String_Filter(GetDsValue(pRsDetail, "STOCKID", I)) & "'")
                    If RowCount(dsStock) > 0 Then
                        If GetDsValue(dsStock, "ONHAND") = 0 Then
                            LCostValue = 0
                        Else
                            LCostValue = (Val(GetDsValue(dsStock, "COSTVALUE")) / Val(GetDsValue(dsStock, "ONHAND"))) * LQuantity
                        End If
                        LAvgCost = Val(GetDsValue(dsStock, "AVGCOST"))
                    Else
                        Exit Sub
                    End If

                    Call cls14Stock.m14StockLocation_OnHand(GetDsValue(pRsDetail, "STOCKID", I), GetDsValue(pRsDetail, "LOCATION"), GetDsValue(pRsDetail, "StkLoca"),
                        LCostValue, LQuantity, New DataSet, False, , , GetDsValue(pRsHeader, "VISITDATE"))

                    'vSql = "DELETE FROM m14StockTrans Where REFER = '" & GetDsValue(pRsHeader, "CODE") & "'"
                    'cls00Connection.UpdateData(vSql)

                    cls14StockTrans.m14Stock_DeleteTransaction(GetDsValue(pRsHeader, "CODE"), GetDsValue(pRsDetail, "STOCKID", I))

                End If
            End With

        Catch ex As Exception
            MsgBox("<z26Clinic.m26Clinic_MediDispense> " & ex.Message)
        End Try
    End Sub
    'finish   - Calculate MediBfGST & MediAfGST then Update to table m26Queue
    Public Sub m26Clinic_MediRecalculate(ByVal pCode As String)
        If vppZClinicGSTInclusive = "" Then Exit Sub
        Try
            Dim intTotalValue, intMediBfGst, intMediAfGst As Double
            Dim ds As DataSet
            ds = cls00Connection.getDataSet("Select sum(TotalVal) as Total from m26QueueMedi where QueueCode ='" & pCode & "'", vpConnStr)
            intTotalValue = Val(GetDsValue(ds, "Total"))

            If vppZClinicGSTInclusive = "Y" Then
                intMediBfGst = intTotalValue / ((vppGstSrRate + 100) / 100)
                intMediAfGst = intTotalValue
                cls00Connection.UpdateData("UPDATE m26Queue SET MediBfGST='" & intMediBfGst & "', MediAfGST='" & intMediAfGst & "'  WHERE Code='" & pCode & "' ", vpConnStr)
            End If

            If vppZClinicGSTInclusive = "N" Then
                intMediAfGst = intTotalValue * ((vppGstSrRate + 100) / 100)
                intMediBfGst = intTotalValue
                cls00Connection.UpdateData("UPDATE m26Queue SET MediBfGST='" & intMediBfGst & "',  MediAfGST='" & intMediAfGst & "' WHERE Code='" & pCode & "' ", vpConnStr)
            End If
        Catch ex As Exception
            MsgBox("<z26Clinic.m26Clinic_MediRecalculate> " & ex.Message)
        End Try
    End Sub
    'finish  
    Public Function GetMediTotalValSum(ByVal pQueueCode As String) As Double
        GetMediTotalValSum = 0
        Try
            Dim vSql As String
            vSql = "Select sum(TotalVal) as SUM from m26QueueMedi where QueueCode = '" & pQueueCode & "'"
            Dim ds As New DataSet
            ds = cls00Connection.getDataSet(vSql)
            If RowCount(ds) < 1 Then Exit Function
            GetMediTotalValSum = Val(GetDsValue(ds, "SUM"))
        Catch ex As Exception
            MsgBox("<z26Clinic.GetMediSumTotalVal> " & ex.Message)
        End Try
    End Function
    'finish
    Public Sub AmemdMediAmount(ByVal pQueueCode As String, ByVal vCurrentMediAf As Double)
        Try
            If GetMediTotalValSum(pQueueCode) <> 0 Then
                Dim Disc As Double = vCurrentMediAf / GetMediTotalValSum(pQueueCode)
                Dim ds As New DataSet
                ds = cls00Connection.getDataSet("Select * from m26QueueMedi where QueueCode='" & pQueueCode & "'")
                For i = 0 To RowCount(ds) - 1
                    Dim NewValue As Double = Disc * GetDsValue(ds, "TotalVal", i)
                    cls00Connection.UpdateData("Update m26QueueMedi set TotalVal='" & NewValue & "' where code = '" & GetDsValue(ds, "code", i) & "' ")
                Next i
            End If
        Catch ex As Exception
            MsgBox("<z26Clinic.AmemdMediAmount> " & ex.Message)
        End Try
    End Sub
End Class
