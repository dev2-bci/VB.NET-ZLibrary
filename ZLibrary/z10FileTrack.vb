Imports System.IO
Imports System.Text.RegularExpressions

Public Class z10FileTrack

#Region "JOB ORDER"
    Public Sub Update_m10JobOrder(ByVal pDsHeader As DataSet, ByVal pAction As String)
        If pDsHeader.Tables(0).Rows(0)!Project.ToString = "" Then Exit Sub

        Dim strSql As String = "", strJobOrder As String = ""
        strJobOrder = pDsHeader.Tables(0).Rows(0)!Project.ToString

        Try
            strSql = "UPDATE m10JobOrder SET BilledAmount = 0 WHERE BilledAmount IS NULL " _
                   & "AND JobOrder = '" & cls00Regional.String_Filter(strJobOrder) & "' "
            cls00Connection.UpdateData(strSql, vpConnStr)

            If pAction = "U" Then
                strSql = "UPDATE m10JobOrder SET BilledAmount =  (SELECT SUM(ValueBase) FROM m02Sales " _
                       & "WHERE Project = '" & cls00Regional.String_Filter(strJobOrder) & "' AND PostStatus='P') " _
                       & "WHERE JobOrder = '" & cls00Regional.String_Filter(strJobOrder) & "' "
                cls00Connection.UpdateData(strSql, vpConnStr) ' Execute SQL Query
            Else
                strSql = "UPDATE m10JobOrder SET BilledAmount =  (SELECT SUM(ValueBase) FROM m02Sales " _
                       & "WHERE Project = '" & cls00Regional.String_Filter(strJobOrder) & "' AND PostStatus='P') " _
                       & "WHERE JobOrder = '" & cls00Regional.String_Filter(strJobOrder) & "' "
                cls00Connection.UpdateData(strSql, vpConnStr) ' Execute SQL Query
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
#End Region

#Region "SOFTWARE TASK"

#End Region

#Region "DOCUMENT REGISTRY"
    Function FileGroup_Exist(ByVal vFileGroup As String) As Boolean
        Try
            Dim Ds10FileGroupSel = New DataSet

            Ds10FileGroupSel = cls00Connection.getDataSet("SELECT * FROM m10FileGroup WHERE FileCode = '" & vFileGroup & "'")

            If RowCount(Ds10FileGroupSel) <= 0 Then
                FileGroup_Exist = False
            Else
                FileGroup_Exist = True
            End If
            Ds10FileGroupSel.Clear()
            Ds10FileGroupSel.Dispose()
        Catch ex As Exception
            FileGroup_Exist = False
            MsgBox("<z10FileTrack.FileGroup_Exist> " & ex.Message)
        End Try
    End Function

    Function Source_Exist(ByVal vSource) As Boolean
        Try
            Dim retval As Object
            Dim obj

            retval = Source_Array()

            For Each obj In retval
                If vSource = obj Then
                    Source_Exist = True
                    Exit Function
                End If
            Next

            Source_Exist = False
        Catch ex As Exception
            Source_Exist = False
            MsgBox("<z10FileTrack.Source_Exist> " & ex.Message)
        End Try
    End Function

    Function Source_Array() As Object
        Try
            Dim x(3) As String

            x(0) = "CC"
            x(1) = "FROM"
            x(2) = "TO"
            Source_Array = x
        Catch ex As Exception
            Source_Array = ""
            MsgBox("<z10FileTrack.Source_Array> " & ex.Message)
        End Try
    End Function

#End Region

#Region "E-DOCUMENT"
    Public Function pReplaceDirectoryFileName(ByVal pName As String) As String
        Try
            pReplaceDirectoryFileName = Regex.Replace(cls00Regional.String_Filter(pName).Trim, "[\/:*?""<>|]", "-")
        Catch ex As Exception
            Throw New Exception("<z10FileTrack.pReplaceDirectoryFileName> " & ex.Message)
        End Try
    End Function

    Public Function pEDocCount(ByVal pPath As String, ByVal pModule As String, ByVal pKeyRef1 As String, ByVal pKeyRef2 As String) As Integer
        pEDocCount = 0
        Try
            Dim count As Integer = 0

            If vppEDocStoreMethod.ToUpper = "SEAFILE" Then
                Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT Count(Code) AS Counter FROM m10EDocument " &
                                                                  "WHERE (      KeyRef1=N'" & pKeyRef1 & "' " &
                                                                  "OR           KeyRef2=N'" & pKeyRef2 & "') " &
                                                                  "AND IsNull(SeafilePath,'')<>'' AND ModuleCode='" & pModule & "' ")
                    pEDocCount = Format2Value(GetDsValue(dsTmp, "Counter"))
                End Using
            Else
                'If (Not System.IO.Directory.Exists(pPath)) Then
                '    Exit Function
                'End If

                'Dim di As DirectoryInfo = New DirectoryInfo(pPath)

                If Directory.Exists(pPath) = False Then Exit Function
                For Each fe In System.IO.Directory.EnumerateFiles(pPath)
                    If InStr(fe, pKeyRef1, CompareMethod.Binary) > 0 Then
                        pEDocCount = pEDocCount + 1
                    End If
                Next

            End If
        Catch ex As Exception
            pEDocCount = 0
        End Try
    End Function
#End Region

End Class
