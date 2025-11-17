Imports ZLibrary

Public Class z02PaymentType
    Function PaymentType_Exist(ByVal vPaymentType As String) As Boolean
        Try
            Dim retval As Object
            Dim obj
            retval = PaymentType_Array

            For Each obj In retval
                If vPaymentType = obj Then
                    PaymentType_Exist = True
                    Exit Function
                End If
            Next

            Dim vDsTemp As New DataSet

            vDsTemp = cls00Connection.getDataSet("SELECT * FROM m01SettleType WHERE SettleType = '" & _
                cls00Regional.String_Filter(vPaymentType) & "' ", vpConnStr)
            If vDsTemp.Tables(0).Rows.Count <= 0 Then
                PaymentType_Exist = False
            Else
                PaymentType_Exist = True
            End If
            vDsTemp.Clear() : vDsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z02PaymentType.PaymentType_Exist> " & ex.Message)
            PaymentType_Exist = False
        End Try
    End Function

    Function PaymentType_Array() As Object
        Try
            Dim x(17) As String
            x(0) = "AMEX"
            x(1) = "CASH"
            x(2) = "CASHIER ORDER"
            x(3) = "CHEQUE"
            x(4) = "CHEQUE / CASH"
            x(5) = "CONTRA"
            x(6) = "CREDIT"
            x(7) = "DEBIT"
            x(8) = "DINERS"
            x(9) = "GIRO"
            x(10) = "JCB"
            x(11) = "MASTER"
            x(12) = "NETS"
            x(13) = "TT"
            x(14) = "TR"
            x(15) = "TRANSFER"
            x(16) = "VISA"
            x(17) = "CHQ-GEN"

            PaymentType_Array = x
        Catch ex As Exception
            MsgBox("<z02PaymentType.PaymentType_Array> " & ex.Message)
            PaymentType_Array = New Object
        End Try
    End Function
End Class
