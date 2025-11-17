
#Region "LIBRARIES"

' Standard Libraries
Imports System.Data.SqlClient

' Customize Libraries
Imports ZLibrary
Imports ZLibrary.mGlobal
Imports ZSelection

#End Region

Public Class z19POS

    Public Sub pViewPOSSalesDetail()
        Try
            vpSearchItem1 = "SELECT m02POSSalesDet.*, m02POSSales.SalesDate,m02POSSales.Location,m02POSSales.POSID,m02POSSales.CustID,m02POSSales.Status,m02POSSales.StaffID,m02POSSales.SalesStaff " & _
                   " From m02POSSalesDet,m02POSSales WHERE m02POSSalesDet.SalesNo=m02POSSales.SalesNo "
        Catch ex As Exception
            MsgBox("<z19POS.pViewPOSSalesDetail> " & ex.Message)
        End Try
    End Sub

    Public Function m02POSSalesDet_StockQuantity(ByVal vSalesNo As String) As Double
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet("SELECT SUM(Quantity) as SQty FROM m02POSSalesDet WHERE SalesNo = '" & cls00Regional.String_Filter(vSalesNo) & "' " & _
            "AND RefType IN (SELECT StockID FROM m14Stock )")
        If RowCount(vRsTemp) <= 0 Then
            m02POSSalesDet_StockQuantity = 0
        Else
            m02POSSalesDet_StockQuantity = Val(GetDsValue(vRsTemp, "SQty"))
        End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function

    Public Function m02POSSalesDet_Value(ByVal vSalesNo As String) As Double
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet("SELECT SUM(Value) as SaValue FROM m02POSSalesDet WHERE SalesNo = '" & cls00Regional.String_Filter(vSalesNo) & "'")
        If RowCount(vRsTemp) <= 0 Then
            m02POSSalesDet_Value = 0
        Else
            m02POSSalesDet_Value = Val(GetDsValue(vRsTemp, "SaValue"))
        End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
End Class
