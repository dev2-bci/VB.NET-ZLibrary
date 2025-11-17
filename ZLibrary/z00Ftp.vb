'written by jiancheng
Imports System.Net
Imports System.IO

Public Class z00Ftp
  
    Public Function DownloadFtpFile(ByVal pFtpFileName As String, ByVal pUserName As String, ByVal pPassword As String, ByVal pDownloadFileName As String) As Boolean
        '[jiancheng] 20140807  download file from ftp server
        'Example: call DownloadFtpFile("ftp://203.118.16.168:22/Test123/test.JPG","share","share","D:\test.JPG")
        DownloadFtpFile = False
        If pFtpFileName.Trim = "" Or pDownloadFileName.Trim = "" Then Exit Function
        Try
            Dim ftp As FtpWebRequest = FtpWebRequest.Create(pFtpFileName)
            ftp.Credentials = New NetworkCredential(pUserName, pPassword)
            ftp.Method = WebRequestMethods.Ftp.DownloadFile
            Dim response As FtpWebResponse = ftp.GetResponse
            Dim stream As Stream = response.GetResponseStream
            Dim sr As StreamReader = New StreamReader(stream, System.Text.Encoding.Default)
            If File.Exists(pDownloadFileName) Then File.Delete(pDownloadFileName)
            Dim fs As FileStream = New FileStream(pDownloadFileName, FileMode.Create)
            Dim buffer(2048) As Byte
            Dim readCount As Integer = stream.Read(buffer, 0, 2048)
            While readCount > 0
                fs.Write(buffer, 0, readCount)
                readCount = stream.Read(buffer, 0, 2048)
            End While
            stream.Close()
            fs.Close()
            response.Close()
            DownloadFtpFile = True
        Catch ex As Exception
            MsgBox("<z00Common.DownloadFtpFile> " & ex.Message)
        End Try
    End Function
    Public Sub UploadFtpFile(ByVal pFileName As String, ByVal pFtpFileName As String, ByVal pUserName As String, ByVal pPassword As String)
        '[jiancheng] 20140807  upload file to ftp server
        'Example: call UploadFtpFile("D:\test.JPG","ftp://203.118.16.168:22/Test123","share","share")
        Try
            If pFileName.Trim = "" Or pFtpFileName.Trim = "" Then Exit Sub
            'Dim newFileName As String = pFtpFolder
            'If newFileName.EndsWith("/") = False Then newFileName = newFileName & "/"
            'newFileName = newFileName & pFileName.Substring(pFileName.LastIndexOf("\") + 1)
            Dim ftp As FtpWebRequest = FtpWebRequest.Create(pFtpFileName)
            ftp.Credentials = New NetworkCredential(pUserName, pPassword)
            ftp.Method = WebRequestMethods.Ftp.UploadFile
            Dim stream As Stream = ftp.GetRequestStream
            Dim fs As FileStream = New FileStream(pFileName, FileMode.Open, FileAccess.Read)
            Dim buffer(2048) As Byte
            Dim readCount As Integer = fs.Read(buffer, 0, 2048)
            While readCount > 0
                stream.Write(buffer, 0, readCount)
                readCount = fs.Read(buffer, 0, 2048)
            End While
            stream.Close()
            fs.Close()
        Catch ex As Exception
            MsgBox("<z00Common.UploadFtpFile> " & ex.Message)
        End Try
    End Sub
    Public Function GetAllFilesInFtpFolder(ByVal pFtpFolder As String, ByVal pUserName As String, ByVal pPassword As String) As String()
        '[jiancheng] 20140807  get all files' names in ftp folder
        Dim file(0) As String
        Try
            If pFtpFolder.Trim <> "" Then
                Dim ftp As FtpWebRequest = FtpWebRequest.Create(pFtpFolder)
                ftp.Credentials = New NetworkCredential(pUserName, pPassword)
                ftp.Method = WebRequestMethods.Ftp.ListDirectory
                Dim response As FtpWebResponse
                Try
                    response = ftp.GetResponse
                Catch ex As Exception
                    Exit Function
                End Try

                Dim sr As StreamReader = New StreamReader(response.GetResponseStream, System.Text.Encoding.Default)
                Dim line As String = sr.ReadLine
                Dim count As Integer = 0
                While Not line Is Nothing
                    count = count + 1
                    ReDim Preserve file(count)
                    file(count - 1) = line
                    line = sr.ReadLine
                End While

                sr.Close()
                response.Close()
            End If

        Catch ex As Exception
            MsgBox("<z00Common.GetAllFilesInFtpFolder> " & ex.Message)
        Finally
            GetAllFilesInFtpFolder = file
        End Try
    End Function
    Public Sub DeleteFtpFile(ByVal pFtpFileName As String, ByVal pUserName As String, ByVal pPassword As String)
        '[jiancheng] 20140807 delete file in ftp
        Try
            Dim ftp As FtpWebRequest = FtpWebRequest.Create(pFtpFileName)
            ftp.Credentials = New NetworkCredential(pUserName, pPassword)
            ftp.Method = WebRequestMethods.Ftp.DeleteFile
            Dim response As FtpWebResponse = ftp.GetResponse
            response.Close()
        Catch ex As WebException
            Dim response As FtpWebResponse = DirectCast(ex.Response, FtpWebResponse)
            If response.StatusCode = FtpStatusCode.ActionNotTakenFileUnavailable Then
                response.Close()
            End If
        Catch ex As Exception
            MsgBox("<z00Common.DeleteFtpFile> " & ex.Message)
        End Try
    End Sub

    Public Function CreateFtpFolder(ByVal pFtpPath As String, ByVal pUserName As String, ByVal pPassword As String) As Boolean
        '[jiancheng]  20140811  check the ftp folder is exist or not ,if not try to create them,return fales only when create failed
        CreateFtpFolder = True
        Try
            Dim paths() As String = Strings.Right(pFtpPath, pFtpPath.Length - 6).Split("/")
            Dim basePath = Strings.Left(pFtpPath, 6)
            basePath = basePath & paths(0) & "/"
            For i = 1 To paths.Length - 1
                If paths(i) <> "" Then
                    basePath = basePath & paths(i) & "/"
                    Try
                        Dim uploadRequest As FtpWebRequest = FtpWebRequest.Create(basePath)
                        uploadRequest.Credentials = New NetworkCredential(pUserName, pPassword)
                        uploadRequest.Method = WebRequestMethods.Ftp.MakeDirectory
                        Dim response As FtpWebResponse = uploadRequest.GetResponse
                    Catch ex As WebException
                        Dim exResponse As FtpWebResponse = DirectCast(ex.Response, FtpWebResponse)
                        If exResponse.StatusCode = FtpStatusCode.ActionNotTakenFileUnavailable Then
                            Continue For
                        Else
                            CreateFtpFolder = False
                            Exit Function
                        End If
                    End Try
                End If
            Next
        Catch ex As Exception
            MsgBox("<z00Common.CreateFtpFolder> " & ex.Message)
        End Try
    End Function

    Public Function CheckFtpFolder(ByVal pFtpPath As String, ByVal pUserName As String, ByVal pPassword As String, ByVal pDirectory As String) As Boolean
        CheckFtpFolder = False
        Try
            Dim Ftp As FtpWebRequest = FtpWebRequest.Create(vpConnStrFTP & pDirectory)
            Ftp.Credentials = New NetworkCredential(pUserName, pPassword)
            Ftp.Method = WebRequestMethods.Ftp.ListDirectoryDetails
            Dim response As FtpWebResponse = Ftp.GetResponse
            CheckFtpFolder = True
            Ftp.Abort()
        Catch ex As WebException
            Dim exResponse As FtpWebResponse = DirectCast(ex.Response, FtpWebResponse)
            If exResponse.StatusCode = FtpStatusCode.ActionNotTakenFileUnavailable Then
                CheckFtpFolder = False
            End If
        End Try
    End Function
End Class
