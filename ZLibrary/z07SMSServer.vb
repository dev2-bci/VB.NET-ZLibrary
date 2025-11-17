Option Explicit On

Imports System.Data.SqlClient

Public Class z07SMSServer
    Public Function pInsertSMS(ByVal DataBaseName As String, _
                                                  ByVal CompNo As String, _
                                                  ByVal SourceModule As String, _
                                                  ByVal SourceDoc As String, _
                                                  ByVal Type As String, _
                                                  ByVal SendStatus As String, _
                                                  ByVal DateIn As String, _
                                                  ByVal TimeIn As String, _
                                                  ByVal Message As String, _
                                                  ByVal SendTo As String, _
                                                  ByVal SendBy As String, _
                                                  ByVal SendDate As String, _
                                                  ByVal SendTime As String, _
                                                  Optional ByVal TargetDB_Name As String = "", Optional ByVal TargetDB_CoNo As String = "") As Boolean
        pInsertSMS = False

        If TargetDB_Name = "" Then TargetDB_Name = vpSqlDatabase
        If TargetDB_CoNo = "" Then TargetDB_CoNo = vpCompanyNo
        Dim ConnnectStr As String = cls00Connection.setNewConnStr(vpSqlServer, TargetDB_Name, "sa", "")
        Dim Con As New SqlConnection(ConnnectStr)
        Try
            Con.Open()
            Con.Close()
        Catch ex As Exception
            pInsertSMS = False : Exit Function
        End Try

        Dim intSqlCode As Integer = cls00Common.InitSqlCode("m07SMSServer ", "DataBaseName", "EntryStaff", vpStaffId, ConnnectStr)
        If cls00Connection.UpdateData("update m07SMSServer set DataBaseName='" & cls00Regional.String_Filter(DataBaseName) & "'," & _
                                                        "CompNo='" & cls00Regional.String_Filter(CompNo) & "'," & _
                                                        "SourceModule='" & cls00Regional.String_Filter(SourceModule) & "'," & _
                                                        "SourceDoc='" & cls00Regional.String_Filter(SourceDoc) & "'," & _
                                                        "Type='" & cls00Regional.String_Filter(Type) & "'," & _
                                                        "SendStatus='" & cls00Regional.String_Filter(SendStatus) & "'," & _
                                                        "DateIn=convert(datetime,'" & DateIn & "',103)," & _
                                                        "TimeIn='" & cls00Regional.String_Filter(TimeIn) & "'," & _
                                                        "Message='" & cls00Regional.String_Filter(Message) & "'," & _
                                                        "SendTo='" & cls00Regional.String_Filter(SendTo) & "'," & _
                                                        "SendBy='" & cls00Regional.String_Filter(SendBy) & "'," & _
                                                        "SendDate=convert(datetime,'" & SendDate & "',103)," & _
                                                        "SendTime='" & cls00Regional.String_Filter(SendTime) & "', " & _
                                                        "EntryStaff='" & vpStaffId & "'," & _
                                                        "EntryDate=convert(datetime,'" & Now & "',103)," & _
                                                        "LastAddEditStaff='" & vpStaffId & "'," & _
                                                        "LastAddEditDate=convert(datetime,'" & Now & "',103) " & _
                                                        " where code=" & intSqlCode, ConnnectStr) = True Then
            pInsertSMS = True
        End If
    End Function
End Class
