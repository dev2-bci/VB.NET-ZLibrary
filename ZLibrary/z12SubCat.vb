Public Class z12SubCat
    Function SubCat_Exist(ByVal vTrCode As String, ByVal vSubCat As String) As Boolean
       try
        Dim retval As Object
        Dim obj

        retval = SubCat_Array(vTrCode)

        For Each obj In retval
            If vSubCat = Trim(Left(obj, 4)) Then
                SubCat_Exist = True
                Exit Function
            End If
        Next

        SubCat_Exist = False
        Catch ex As Exception
            MsgBox("<z12SubCat.SubCat_Exist> " & Err.Description)
            SubCat_Exist = False
        End Try
    End Function

    Function SubCat_Array(ByVal vTrCode As String) As Object
        Try
            Dim X(2) As String

            Select Case Trim(vTrCode)
                Case "MAT", "MATR"
                    X(0) = "FROM"
                    X(1) = "TO"
                Case "WIP"
                    X(0) = "COG COST-OF-GOODS"
                    X(1) = "WIP WORK-IN-PROGRESS"
            End Select

            SubCat_Array = X
        Catch ex As Exception
            MsgBox("<z12SubCat.SubCat_Array> " & Err.Description)
            SubCat_Array = Nothing
        End Try
    End Function
End Class
