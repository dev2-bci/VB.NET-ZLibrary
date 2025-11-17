Public Class z37DPCredit
    Private Shared Process_Z37DPCredit_1 As Long
    Public Function m37DPCredit_CallCreditInfo(ByVal pEntityNo As String) As Boolean
        m37DPCredit_CallCreditInfo = False
        Try
            cls00CommandLine.pProcessEndByID(Process_Z37DPCredit_1)
            Process_Z37DPCredit_1 = Shell("""Z37DPCredit.exe""" & " " & vpSqlServer & ",999,1," & vpStaffId & "," & vpStaffName & "," & vpGroupAuthority & "," & vpCompanyNo & ", , , ," & pEntityNo & ",", AppWinStyle.NormalFocus)
            m37DPCredit_CallCreditInfo = True
        Catch ex As Exception

        End Try
    End Function
End Class
