Public Class z02GLClass
    'finish
    Function GlClass_Exist(ByVal vGlClass As String) As Boolean
        GlClass_Exist = False
        Try
            Dim retval As Object

            retval = GlClass_Array()

            For Each obj In retval
                If obj Is Nothing Then Continue For
                If vGlClass = obj.ToString Then
                    GlClass_Exist = True
                    Exit Function
                End If
            Next

        Catch ex As Exception
            MsgBox("<z02GLClass.GlClass_Exist> " & ex.Message)
            GlClass_Exist = False
        End Try
    End Function
    'finish
    Function GlClass_Array() As Object
        Try
            Dim x(9) As String

            x(0) = "ASSETS"
            x(1) = "COST OF GOODS SOLD"
            x(2) = "EQUITY"
            x(3) = "EXPENSES"
            x(4) = "LIABILITY"
            x(5) = "SALES"
            x(6) = "GROSS PROFIT"
            x(7) = "OTHER INCOME"
            x(8) = "OTHER EXPENSES"

            GlClass_Array = x
            Exit Function
ErrorHandle:
        Catch ex As Exception
            MsgBox("<z02GLClass.GlClass_Array> " & ex.Message)
            GlClass_Array = Nothing
        End Try
    End Function
End Class
