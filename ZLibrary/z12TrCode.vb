Public Class z12TrCode
    'finish
    Function TrCode_Array() As Object
        Try
            Dim X(2) As String

            X(0) = "MATR MATERIAL TRANSFER"
            X(1) = "WIP     WORK-IN-PROGRESS"

            TrCode_Array = X
        Catch ex As Exception
            MsgBox("<z12TrCode.TrCode_Array> " & Err.Description)
            TrCode_Array = Nothing
        End Try
    End Function
    'finish
    Function TrCode_Exist(ByVal vTrCode As String) As Boolean
        Try
            TrCode_Exist = False
            Dim retval As Object
            Dim obj

            retval = TrCode_Array()

            For Each obj In retval
                If vTrCode = Trim(Left(obj, 4)) Then
                    TrCode_Exist = True
                    Exit Function
                End If
            Next

        Catch ex As Exception
            MsgBox("<z12TrCode.TrCode_Array> " & Err.Description)
            TrCode_Exist = False
        End Try
    End Function
End Class
