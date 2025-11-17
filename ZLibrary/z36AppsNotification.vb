Option Explicit On
Imports System.Data.SqlClient
Imports ZSelection
Imports System.Web.Script.Serialization
Imports System.Text

Public Class z36AppsNotification
    Public Function pInsertAppsNotification(ByVal pRefNo As String, ByVal vTitle As String, ByVal vMSG As String, ByVal vMSGPN As String, ByVal pDsDataSet As DataSet, ByVal vModuleX As String, ByVal vFromModule As String) As Integer
        pInsertAppsNotification = 0

        Dim intSqlCode As Integer = cls00Common.InitSqlCode("m36AppsNotification", "DocNo", "EntryStaff", vpStaffId, vpConnStr)
        If intSqlCode = 0 Then Exit Function

        Dim conn As New SqlConnection(vpConnStr)

        Try
            If Trim(cls00Common.pGetFiledValue("HPHIRE88", "WebAcctToken", "IC_NO", GetDsValue(pDsDataSet, "IC_NO"), vpConnStrZW88)).Length = 0 Then
                Exit Function
            End If

            Dim strSql As String = " UPDATE m36AppsNotification SET " &
                                    " NotificationDate=GetDate()," &
                                    " ModuleX=@txtModuleX," &
                                    " DocNo=@txtDocNo," &
                                    " RegNo=@txtRegNo," &
                                    " Rev=@txtRev  ," &
                                    " NotificationMsg=@txtNotificationMsg  ," &
                                    " NotificationTitle=@txtNotificationTitle  ," &
                                    " TotalDevice=@txtTotalDevice  ," &
                                    " TotalSuccess=@txtTotalSuccess  ," &
                                    " TotalFail=@txtTotalFail  ," &
                                    " ICNo=@txtICNo  ," &
                                    " EntryStaff=@txtStaff, " &
                                    " EntryDate=GetDate(), " &
                                    " LastAddEditStaff=@txtStaff, " &
                                    " LastAddEditDate=GetDate() " &
                                    " WHERE Code =@Code "

            ' Establish Connection
            conn.Open()

            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()

            cmdSql.CommandText = strSql
            ' Add Parameters

            Dim strMsg As String = "", strTitle As String = ""

            cmdSql.Parameters.Add(New SqlParameter("@txtDocNo", SqlDbType.NVarChar)).Value = pRefNo
            cmdSql.Parameters.Add(New SqlParameter("@txtModuleX", SqlDbType.NVarChar)).Value = vModuleX
            cmdSql.Parameters.Add(New SqlParameter("@txtNotificationMsg", SqlDbType.NVarChar)).Value = vMSG
            cmdSql.Parameters.Add(New SqlParameter("@txtNotificationTitle", SqlDbType.NVarChar)).Value = vTitle
            cmdSql.Parameters.Add(New SqlParameter("@txtStaff", SqlDbType.NVarChar)).Value = vpStaffId
            cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal)).Value = intSqlCode

            Select Case vFromModule
                Case "Z01Setup_Promotion"
                    cmdSql.Parameters.Add(New SqlParameter("@txtRegNo", SqlDbType.NVarChar)).Value = ""
                    cmdSql.Parameters.Add(New SqlParameter("@txtRev", SqlDbType.NVarChar)).Value = ""
                    cmdSql.Parameters.Add(New SqlParameter("@txtICNo", SqlDbType.NVarChar)).Value = GetDsValue(pDsDataSet, "IC_NO")
                Case "Z13DueMonitoring"
                    cmdSql.Parameters.Add(New SqlParameter("@txtRegNo", SqlDbType.NVarChar)).Value = GetDsValue(pDsDataSet, "reg_no")
                    cmdSql.Parameters.Add(New SqlParameter("@txtRev", SqlDbType.NVarChar)).Value = GetDsValue(pDsDataSet, "rev")
                    cmdSql.Parameters.Add(New SqlParameter("@txtICNo", SqlDbType.NVarChar)).Value = GetDsValue(pDsDataSet, "IC_NO")
                Case "Z05MI"
                    cmdSql.Parameters.Add(New SqlParameter("@txtRegNo", SqlDbType.NVarChar)).Value = GetDsValue(pDsDataSet, "reg_no")
                    cmdSql.Parameters.Add(New SqlParameter("@txtRev", SqlDbType.NVarChar)).Value = GetDsValue(pDsDataSet, "rev")
                    cmdSql.Parameters.Add(New SqlParameter("@txtICNo", SqlDbType.NVarChar)).Value = GetDsValue(pDsDataSet, "IC_NO")
            End Select

            'PUSH NOTIFICATIONS
            Dim message As String = "{""json"":""{action:'send',modulex:'" & vModuleX & "',title:'" & vTitle & "',message:'" & vMSGPN & "',target:[{appid:'MT-ZOOMM',userid:['" & GetDsValue(pDsDataSet, "IC_NO") & "']}]}""}"
            Dim result = cls00Common.pWebRequest("https://wcfnotification.zoommapps.com/Service.svc/wsMsg", "POST", message, Nothing, "application/json")
            Dim resultObj As Hashtable = New JavaScriptSerializer().Deserialize(Of Hashtable)(result)
            Dim TotalDevice As Decimal = 0, TotalSuccess As Decimal = 0, TotalFail As Decimal = 0

            If resultObj("wsMsgResult").ToString().Equals("No Record Found") Then
                cmdSql.Parameters.Add(New SqlParameter("@txtTotalSuccess", SqlDbType.Decimal)).Value = 0
                cmdSql.Parameters.Add(New SqlParameter("@txtTotalDevice", SqlDbType.Decimal)).Value = 0
                cmdSql.Parameters.Add(New SqlParameter("@txtTotalFail", SqlDbType.Decimal)).Value = 0
            Else
                Dim wsMsgResultSuccess As Hashtable = New JavaScriptSerializer().Deserialize(Of Hashtable)(resultObj("wsMsgResult").ToString())
                Dim wsMsgResultFailure As Hashtable = New JavaScriptSerializer().Deserialize(Of Hashtable)(resultObj("wsMsgResult").ToString())
                If wsMsgResultSuccess.ContainsKey("success") Then
                    Dim success As Integer = wsMsgResultSuccess("success")
                    If success > 0 Then
                        TotalSuccess = success
                    Else
                        TotalSuccess = 0
                    End If
                End If

                If wsMsgResultFailure.ContainsKey("failure") Then
                    Dim failure As Integer = wsMsgResultFailure("failure")
                    If failure > 0 Then
                        TotalFail = failure
                    Else
                        TotalFail = 0
                    End If
                End If

                cmdSql.Parameters.Add(New SqlParameter("@txtTotalSuccess", SqlDbType.Decimal)).Value = TotalSuccess
                cmdSql.Parameters.Add(New SqlParameter("@txtTotalDevice", SqlDbType.Decimal)).Value = TotalSuccess + TotalFail
                cmdSql.Parameters.Add(New SqlParameter("@txtTotalFail", SqlDbType.Decimal)).Value = TotalFail
            End If

            ' Execute Query
            cmdSql.ExecuteNonQuery()

            If TotalSuccess > 0 Then
                pInsertAppsNotification = TotalSuccess
            End If

        Catch ex As Exception
            MsgBox("<pInsertAppsNotification> " & ex.Message)
        Finally
            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        End Try

    End Function



End Class
