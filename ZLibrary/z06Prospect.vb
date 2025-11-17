Option Explicit On

Public Class z06Prospect
    Public Sub Update_Prospect(ByVal pDsHeader As DataSet, ByVal pAction As String)
        Try
            Dim strSql As String
            With pDsHeader
                If pAction = "U" Then
                    ' Update VoucherNumber and BilledValue
                    strSql = "UPDATE m06Prospect SET VoucherNumber = '" & cls00Regional.String_Filter(.Tables(0).Rows(0)!VoucherNumber.ToString) & "' " &
                             "WHERE ProspectID = '" & cls00Regional.String_Filter(.Tables(0).Rows(0)!ProspectID.ToString) & "' "
                    cls00Connection.UpdateData(strSql, vpConnStr)

                Else ' Reverse
                    ' Clear VoucherNumber and BilledValue
                    strSql = "UPDATE m06Prospect SET VoucherNumber = '' " &
                             "WHERE ProspectID = '" & cls00Regional.String_Filter(.Tables(0).Rows(0)!ProspectID.ToString) & "' "
                    cls00Connection.UpdateData(strSql, vpConnStr)
                End If

                Recal_Prospect_BilledValue(.Tables(0).Rows(0)!ProspectID.ToString)
            End With
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub Recal_Prospect_BilledValue(ByVal pProspectID As String)
        Try
            Dim strSql As String

            strSql = "UPDATE m06Prospect SET BilledValue = " &
                     "(SELECT SUM(ValueBase) FROM m02Sales WHERE PostStatus = 'P' AND ProspectID = m06Prospect.ProspectID) " &
                     "WHERE ProspectID = '" & cls00Regional.String_Filter(pProspectID) & "' "
            cls00Connection.UpdateData(strSql, vpConnStr)

            strSql = "UPDATE m06Prospect SET BilledValue = 0 " &
                     "WHERE ProspectID = '" & cls00Regional.String_Filter(pProspectID) & "' AND BilledValue IS NULL "
            cls00Connection.UpdateData(strSql, vpConnStr)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
End Class
