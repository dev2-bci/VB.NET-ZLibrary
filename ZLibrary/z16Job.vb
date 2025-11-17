Public Class z16Job
    Public Sub m16Job_Recalculate(ByVal vJobNo As String)
        Try
            Dim vTable As String
            Dim vSql As String
            Dim vCostType() As String
            Dim vModuleX() As String
            Dim vTable1() As String
            Dim i As Integer
            Dim vTemp As New DataSet
            Dim vTempVal As Double

            vCostType = Split("'MAT','MC','SC','LB','OT'", ",")
            vModuleX = Split("'PURO','APIN','APPO','PAYV','OTHR','JRNV'", ",")

            vTable = "m16Job"

            vTable1 = Split("StockCost,MachineryCost,SubConCost,LabourCost,OtherCost", ",")

            For i = 0 To 4
                vTemp = cls00Connection.getDataSet("SELECT SUM(BaseAmt) as V FROM m12ProjectTransaction WHERE COSTTYPE = " & vCostType(i) & _
                    " AND m12ProjectTransaction.ProjectCode = '" & cls00Regional.String_Filter(vJobNo) & "' AND MODULEX <> 'APPO'")
                If RowCount(vTemp) <= 0 Then
                    vTempVal = 0
                Else
                    vTempVal = Val(GetDsValue(vTemp, "v"))
                End If
                vTemp.Clear()
                vTemp = cls00Connection.getDataSet("SELECT SUM(BaseAmt) as V FROM m12ProjectTransaction WHERE COSTTYPE = " & vCostType(i) & _
                    " AND m12ProjectTransaction.ProjectCode = '" & cls00Regional.String_Filter(vJobNo) & "' AND MODULEX = 'APPO'")
                If Not RowCount(vTemp) <= 0 Then
                    vTempVal = vTempVal - Val(GetDsValue(vTemp, "v"))
                End If

                vTemp.Clear()
                vTemp.Dispose()

                vSql = "UPDATE m16Job SET " & vTable1(i) & " = " & vTempVal & _
                    " WHERE JobNo = '" & cls00Regional.String_Filter(vJobNo) & "'"

                cls00Connection.UpdateData(vSql)
            Next i

            'Job Master
            vSql = "UPDATE m16Job SET BilledValue = " & _
                    "(SELECT SUM(m02SalesDet.ValueBase) From m02Sales,m02SalesDet WHERE " & _
                    " m02Sales.VoucherNumber = m02SalesDet.VoucherNumber AND m02Sales.PostStatus = 'P' " & _
                    " AND m02SalesDet.SubCode = 'JOBN' AND m02SalesDet.RefType = m16Job.JobNo) " & _
                    "WHERE JobNo = '" & cls00Regional.String_Filter(vJobNo) & "' "
            cls00Connection.UpdateData(vSql)

            'Cost Detail
            vSql = "UPDATE m12ProjectCostDet SET BilledValue = " & _
                    "(SELECT SUM(m02SalesDet.ValueBase) From m02Sales,m02SalesDet WHERE " & _
                    " m02Sales.VoucherNumber = m02SalesDet.VoucherNumber AND m02Sales.PostStatus = 'P' " & _
                    " AND m02SalesDet.SubCode = 'JOBN' AND m02SalesDet.RefType = m12ProjectCostDet.ProjectCode " & _
                    " AND m02SalesDet.CostCode = m12ProjectCostDet.DetailCode ) " & _
                    "WHERE ProjectCode = '" & cls00Regional.String_Filter(vJobNo) & "' "
            cls00Connection.UpdateData(vSql)
        Catch ex As Exception
            MsgBox("<z16Job.m16Job_Recalculate> " & ex.Message)
        End Try
    End Sub
End Class
