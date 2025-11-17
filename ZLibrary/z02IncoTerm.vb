Imports ZLibrary

Public Class z02IncoTerm
    Function IncoTerm_Exist(ByVal vIncoTerm As String) As Boolean
        Try
            Dim retval As Object
            Dim obj
            retval = IncoTerm_Array()

            For Each obj In retval
                If vIncoTerm = obj Then
                    IncoTerm_Exist = True
                    Exit Function
                End If
            Next

            Dim vDsTemp As New DataSet

            vDsTemp = cls00Connection.getDataSet("SELECT * FROM m02terms WHERE terms = '" &
                cls00Regional.String_Filter(vIncoTerm) & "' ", vpConnStr)
            If vDsTemp.Tables(0).Rows.Count <= 0 Then
                IncoTerm_Exist = False
            Else
                IncoTerm_Exist = True
            End If
            vDsTemp.Clear() : vDsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z02IncoTerm.IncoTerm_Exist> " & ex.Message)
            IncoTerm_Exist = False
        End Try
    End Function

    Function IncoTerm_Array() As Object
        Try
            Dim x(8) As String
            x(0) = "C.O.D"
            x(1) = "E-INVOICE"
            x(2) = "7 DAYS"
            x(3) = "14 DAYS"
            x(4) = "30 DAYS"
            x(5) = "CREDIT CARD"
            x(6) = "60 DAYS"
            x(7) = "GIRO"


            IncoTerm_Array = x
        Catch ex As Exception
            MsgBox("<z02IncoTerm.IncoTerm_Array> " & ex.Message)
            IncoTerm_Array = New Object
        End Try
    End Function
End Class
