Public Class z12ProjectCostType
    Function ProjectCostType_Array() As Object
        Dim x(5) As String

        x(0) = "MAT MATERIAL/STOCK"
        x(1) = "MC  MACHINERY"
        x(2) = "SC  SUB-CONTRACT"
        x(3) = "LB  LABOUR"
        x(4) = "OT  OTHERS"

        ProjectCostType_Array = x
    End Function
    Function ProjectCostType_Exist(ByVal vProjectCostType) As Boolean
        Dim retval As Object
        Dim obj

        retval = ProjectCostType_Array

        For Each obj In retval
            If vProjectCostType = Trim$(Left(obj, 3)) Then
                ProjectCostType_Exist = True
                vpSearchItem1 = Trim$(Left(obj, 3))
                Exit Function
            End If
        Next

        ProjectCostType_Exist = False
    End Function

End Class
