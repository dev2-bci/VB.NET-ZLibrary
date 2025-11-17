Imports System.Net
Imports System.Net.Security
Imports System.Security.Cryptography.X509Certificates
Imports System.Text
Imports System.Web.Script.Serialization
Imports System.Threading

Public Class zSeafile
    Private Shared Process_ZSeafile_1 As Long
    Public Function mSeafile_Seafile(ByVal pVariable As String, ByVal pModuleCaseNo As Integer) As Boolean
        mSeafile_Seafile = False
        Try
            cls00CommandLine.pProcessEndByID(Process_ZSeafile_1)
            Process_ZSeafile_1 = Shell("""ZSeafile.exe""" & " " & vpSqlServer & ",999," & pModuleCaseNo & "," & vpStaffId & "," & vpStaffName & "," & vpGroupAuthority & "," & vpCompanyNo & ", , , ," & pVariable & ",", AppWinStyle.NormalFocus)

            Do
                Thread.Sleep(1000)

                Dim p() As Process = Process.GetProcessesByName("ZSeafile")

                If p.Count = 0 Then
                    mSeafile_Seafile = True
                End If
            Loop While Not mSeafile_Seafile
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Function

    Private Function AcceptAllCert(ByVal sender As Object, ByVal cert As X509Certificate, ByVal chain As X509Chain, ByVal sslPolicyError As SslPolicyErrors) As Boolean
        AcceptAllCert = True
    End Function

    Public Sub pCreateSeafileAccount(ByVal pSeafileEmail As String, ByVal pSeafilePassword As String)
        Try
            ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls
            ServicePointManager.ServerCertificateValidationCallback = New RemoteCertificateValidationCallback(AddressOf AcceptAllCert)

            'GET TOKEN
            Dim GetToken = pWebRequest(IIf(vppEDocServer.EndsWith("/") = False, vppEDocServer & "/", vppEDocServer) & "api2/auth-token/", "POST", "username=" & vppEDocDefAdminID & "&password=" & vppEDocDefAdminPassword & "")
            Dim resultObj As Hashtable = New JavaScriptSerializer().Deserialize(Of Hashtable)(GetToken)
            Dim Token As String = resultObj("token")

            'PUT AUTHORIZATION HEADER
            Dim headers As New Hashtable
            headers.Add("Authorization", "Token " & Token & "")

            Dim CreateAccount = pWebRequest(IIf(vppEDocServer.EndsWith("/") = False, vppEDocServer & "/", vppEDocServer) & "api2/accounts/" & pSeafileEmail & "/", "PUT", "password=" & pSeafilePassword & "", headers)
            Dim AddGroupMember = pWebRequest(IIf(vppEDocServer.EndsWith("/") = False, vppEDocServer & "/", vppEDocServer) & "api2/groups/" & vppEDocGroupID & "/members/", "PUT", "user_name=" & pSeafileEmail & "", headers)

        Catch ex As Exception
            MsgBox("<zSeafile>.pDeleteSeafileAccount" & ex.Message)
        End Try
    End Sub

    Public Sub pDeleteSeafileAccount(ByVal pSeafileEmail As String, ByVal pSeafilePassword As String)
        Try
            ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls
            ServicePointManager.ServerCertificateValidationCallback = New RemoteCertificateValidationCallback(AddressOf AcceptAllCert)

            'GET TOKEN
            Dim GetToken = pWebRequest(IIf(vppEDocServer.EndsWith("/") = False, vppEDocServer & "/", vppEDocServer) & "api2/auth-token/", "POST", "username=" & vppEDocDefAdminID & "&password=" & vppEDocDefAdminPassword & "")
            Dim resultObj As Hashtable = New JavaScriptSerializer().Deserialize(Of Hashtable)(GetToken)
            Dim Token As String = resultObj("token")

            'PUT AUTHORIZATION HEADER
            Dim headers As New Hashtable
            headers.Add("Authorization", "Token " & Token & "")

            Dim DeleteAccount = pWebRequest(IIf(vppEDocServer.EndsWith("/") = False, vppEDocServer & "/", vppEDocServer) & "api2/accounts/" & pSeafileEmail & "/", "DELETE", "", headers)

        Catch ex As Exception
            MsgBox("<zSeafile>.pDeleteSeafileAccount" & ex.Message)
        End Try
    End Sub

    Public Function pWebRequest(URL As String, method As String, POSTdata As String, Optional ByVal customHeaders As Hashtable = Nothing,
                               Optional ByVal contentType As String = "application/x-www-form-urlencoded", Optional ByVal encodingType As String = "ASCII") As String
        Dim responseData As String = ""
        Try
            Dim cookieJar As New Net.CookieContainer()
            Dim hwrequest As Net.HttpWebRequest = Net.WebRequest.Create(URL)
            hwrequest.CookieContainer = cookieJar
            hwrequest.Accept = "*/*"
            hwrequest.AllowAutoRedirect = True
            hwrequest.UserAgent = "http_requester/0.1"
            hwrequest.Timeout = 60000
            hwrequest.Method = method

            If customHeaders IsNot Nothing Then
                If customHeaders.Count > 0 Then
                    For Each ele As DictionaryEntry In customHeaders
                        hwrequest.Headers.Add(ele.Key, ele.Value)
                    Next
                End If
            End If

            If hwrequest.Method = "POST" Or hwrequest.Method = "PUT" Or hwrequest.Method = "DELETE" Then
                hwrequest.ContentType = contentType
                'hwrequest.ContentType = "text/xml; charset=utf-8"
                If encodingType.Equals("ASCII") Then
                    Dim encoding As New ASCIIEncoding() 'Use UTF8Encoding for XML requests
                    Dim postByteArray() As Byte = encoding.GetBytes(POSTdata)
                    hwrequest.ContentLength = postByteArray.Length
                    Dim postStream As IO.Stream = hwrequest.GetRequestStream()
                    postStream.Write(postByteArray, 0, postByteArray.Length)
                    postStream.Close()
                ElseIf encodingType.Equals("UTF-8") Then
                    Dim encoding As New UTF8Encoding() 'Use UTF8Encoding for XML requests
                    Dim postByteArray() As Byte = encoding.GetBytes(POSTdata)
                    hwrequest.ContentLength = postByteArray.Length
                    Dim postStream As IO.Stream = hwrequest.GetRequestStream()
                    postStream.Write(postByteArray, 0, postByteArray.Length)
                    postStream.Close()
                End If
            End If
            Dim hwresponse As Net.HttpWebResponse = hwrequest.GetResponse()
            If hwresponse.StatusCode = Net.HttpStatusCode.OK Then
                Dim responseStream As IO.StreamReader =
        New IO.StreamReader(hwresponse.GetResponseStream())
                responseData = responseStream.ReadToEnd()
            End If
            hwresponse.Close()
        Catch e As Exception
            responseData = "An error occurred: " & e.Message
        End Try
        Return responseData
    End Function

    Public Function pGetToken() As String
        pGetToken = ""
        Try
            pGetToken = cls00Common.pGetFiledValue("m03Staff", "SeafileToken", "StaffID", vpStaffId, vpConnStr)
            If pGetToken.Trim.Length = 0 Then
                Dim email As String = cls00Common.pGetFiledValue("m03Staff", "EmailCompany", "StaffID", vpStaffId, vpConnStr)

                If email.Trim.Length > 0 Then
                    Dim json As String = pWebRequest(IIf(vppEDocServer.EndsWith("/") = False, vppEDocServer & "/", vppEDocServer) & "api2/auth-token/", "POST", "username=" & email & "&password=superdew")
                    Try
                        Dim jsObj As Hashtable = New JavaScriptSerializer().Deserialize(Of Hashtable)(json)
                        pGetToken = jsObj("token")
                        pSaveToken(pGetToken)
                    Catch ex As Exception
                        Throw New Exception(json)
                    End Try
                End If
            End If
        Catch ex As Exception
            Throw New Exception("<zSeafile.pGetToken> " & ex.Message)
        End Try
    End Function

    Public Function pSaveToken(ByVal pToken As String) As Boolean
        pSaveToken = False
        Try
            cls00Connection.UpdateData("UPDATE m03Staff SET SeafileToken = '" & cls00Regional.String_Filter(pToken) & "', LastAddEditStaff = '" & cls00Regional.String_Filter(vpStaffId) & "', " _
                                        & " LastAddEdit = GETDATE() WHERE StaffID = '" & cls00Regional.String_Filter(vpStaffId) & "';")
            pSaveToken = True
        Catch ex As Exception
            Throw New Exception("<zSeafile.pSaveToken> " & ex.Message)
        End Try
    End Function

    Public Function pSaveTokenCreate(ByVal pToken As String, ByVal pStaffID As String) As Boolean
        pSaveTokenCreate = False
        Try
            cls00Connection.UpdateData("UPDATE m03Staff SET SeafileToken = '" & cls00Regional.String_Filter(pToken) & "', LastAddEditStaff = '" & cls00Regional.String_Filter(vpStaffId) & "', " _
                                        & " LastAddEdit = GETDATE() WHERE StaffID = '" & cls00Regional.String_Filter(pStaffID) & "';")
            pSaveTokenCreate = True
        Catch ex As Exception
            Throw New Exception("<zSeafile.pSaveToken> " & ex.Message)
        End Try
    End Function

End Class
