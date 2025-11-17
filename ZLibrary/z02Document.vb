Public Class z02Document
    Function Document_Array() As Object
        Try
            Dim x(4) As String
            x(0) = "CREDIT NOTE    ARCN   "
            x(1) = "DEBIT NOTE     ARDN   "
            x(2) = "SALES INVOICE  ARIN   "
            x(3) = "SALES JOURNAL  ARSJ   "
            If vpMod0270 Then
                ReDim Preserve x(5)
                x(4) = "DISCOUNT NOTE  ARDC   "
            End If
            Document_Array = x
        Catch ex As Exception
            MsgBox("<z02Document.Document_Array> " & ex.Message)
            Document_Array = Nothing
        End Try
    End Function
End Class
