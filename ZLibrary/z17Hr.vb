Imports ZLibrary
Public Class z17Hr
    Public Function m03Department_SubLedgerCode(ByVal pDepartment As String) As String
        m03Department_SubLedgerCode = ""
        Try
            Dim vSql As String
            Dim vRsTemp As New DataSet

            vSql = "SELECT SubLedgerCode FROM m03Department WHERE Department = '" & cls00Regional.String_Filter(pDepartment) & "' "

            vRsTemp = cls00Connection.getDataSet(vSql, vpConnStr)

            If vRsTemp.Tables(0).Rows.Count <= 0 Then
                m03Department_SubLedgerCode = ""
            Else
                m03Department_SubLedgerCode = cls00Regional.Nothing_toString(vRsTemp.Tables(0).Rows(0)!SubLedgerCode)
            End If
        Catch ex As Exception
            MsgBox("<z17Hr.m03Department_SubLedgerCode> " & Err.Description)
        End Try
    End Function

    Public Function IsHoliday(ByVal pDate As Date) As Boolean
        IsHoliday = False
        Try
            Using dsTemp = cls00Connection.getDataSet("select 1 from m17Holiday where convert(datetime,Holiday,103)=convert(date,'" & pDate.ToString("dd/MM/yyyy") & "',103)")
                If RowCount(dsTemp) > 0 Then IsHoliday = True
            End Using
        Catch ex As Exception
            MsgBox("<z17Hr.IsHoliday> " & Err.Description)
        End Try
    End Function

    Public Function IsHoliday(ByVal pDate As Date, ByRef pHolidayDesc As String) As Boolean
        IsHoliday = False
        Try
            Using dsTemp = cls00Connection.getDataSet("select [Description] from m17Holiday where convert(datetime,Holiday,103)=convert(date,'" & pDate.ToString("dd/MM/yyyy") & "',103)")
                If RowCount(dsTemp) > 0 Then IsHoliday = True : pHolidayDesc = GetDsValue(dsTemp, "Description")
            End Using
        Catch ex As Exception
            MsgBox("<z17Hr.IsHoliday> " & Err.Description)
        End Try
    End Function
End Class
