Option Explicit On

Imports System.Data.SqlClient

Public Class z03Staff
    Public Function StaffId_Exist(ByVal pStaff As String) As Boolean
        StaffId_Exist = False

        Dim ds03StaffSel As New DataSet

        Try
            ds03StaffSel = cls00Connection.getDataSet("SELECT * FROM m03Staff WHERE StaffId = '" & cls00Regional.String_Filter(pStaff) & "'", vpConnStr)

            If ds03StaffSel.Tables(0).Rows.Count <= 0 Then
                vpSearchItem1 = ""
                StaffId_Exist = False
            Else
                vpSearchItem1 = ds03StaffSel.Tables(0).Rows(0)!Name.ToString
                StaffId_Exist = True
            End If

            ds03StaffSel.Clear()
            ds03StaffSel.Dispose()
        Catch ex As Exception
            MsgBox("Error occurred in StaffId_Exist " & Err.Description)
        End Try
    End Function

    Public Function m03Staff_getWebLoginID(ByVal pStaffID As String) As String
        Try
            'DECLARE LOCAL VARIABLES
            Dim lSqlStr As String, WEBId As String, lDsGetWebID As New DataSet

            lSqlStr = "SELECT WEBId FROM m03Staff WHERE StaffId = '" & cls00Regional.String_Filter(pStaffID) & "' "
            lDsGetWebID = cls00Connection.getDataSet(lSqlStr, vpConnStr)

            'ASSIGN VARIABLE WITH RELEVANT VALUE
            If lDsGetWebID.Tables(0).Rows.Count > 0 Then
                WEBId = cls00Regional.Nothing_toString(lDsGetWebID.Tables(0).Rows(0)!WEBId)
            Else
                WEBId = ""
            End If
            'RETURN STRING TO CALLING FUNCTION
            m03Staff_getWebLoginID = WEBId
            lDsGetWebID.Clear()
            lDsGetWebID.Dispose()
        Catch ex As Exception
            MsgBox("Error occurred in m03Staff_getWebLoginID " & Err.Description)
            m03Staff_getWebLoginID = ""
        End Try
    End Function

    Public Function m03Staff_getLocation(ByVal pStaffID As String) As String
        Try
            'DECLARE LOCAL VARIABLES
            Dim lSqlStr As String, LSlocation As String, lDsGetLocation As New DataSet

            lSqlStr = "SELECT Location FROM m03Staff WHERE StaffId = '" & cls00Regional.String_Filter(pStaffID) & "' "
            lDsGetLocation = cls00Connection.getDataSet(lSqlStr, vpConnStr)

            'ASSIGN VARIABLE WITH RELEVANT VALUE
            If lDsGetLocation.Tables(0).Rows.Count > 0 Then
                LSlocation = cls00Regional.Nothing_toString(lDsGetLocation.Tables(0).Rows(0)!location)
            Else
                LSlocation = ""
            End If
            'RETURN STRING TO CALLING FUNCTION
            m03Staff_getLocation = LSlocation
            lDsGetLocation.Clear()
            lDsGetLocation.Dispose()
        Catch ex As Exception
            MsgBox("Error occurred in m03Staff_getLocation " & Err.Description)
            m03Staff_getLocation = ""
        End Try
    End Function

    Public Function Staff_getBranch(ByVal pStaffID As String) As String
        Dim strSqlStr As String, strBranchID As String = "", dsGetBranch As New DataSet

        Try
            strSqlStr = "SELECT LocationID FROM m03Staff WHERE StaffId = '" & cls00Regional.String_Filter(pStaffID) & "' "
            dsGetBranch = cls00Connection.getDataSet(strSqlStr, vpConnStr)

            If dsGetBranch.Tables(0).Rows.Count <= 0 Then
                strBranchID = ""
            Else
                strBranchID = dsGetBranch.Tables(0).Rows(0)!LocationID.ToString
            End If

            dsGetBranch.Clear()
            dsGetBranch.Dispose()
        Catch ex As Exception
            MsgBox("Error occurred in Staff_getBranch " & Err.Description)
        End Try

        Staff_getBranch = StrBranchID
    End Function

    Public Function Staff_getDeptSubledger(ByVal pStaffID As String) As String
        Staff_getDeptSubledger = ""
        Try
            'DECLARE LOCAL VARIABLES
            Dim lSqlStr As String, lDeptSubledger As String, lRsGetDeptSubledger As New DataSet

            lSqlStr = "SELECT DeptSubledger FROM m03Staff WHERE StaffId = '" & cls00Regional.String_Filter(pStaffID) & "' "
            lRsGetDeptSubledger = cls00Connection.getDataSet(lSqlStr, vpConnStr)

            'ASSIGN VARIABLE WITH RELEVANT VALUE
            If lRsGetDeptSubledger.Tables(0).Rows.Count <= 0 Then
                lDeptSubledger = ""
            Else
                lDeptSubledger = lRsGetDeptSubledger.Tables(0).Rows(0)!deptsubledger.ToString
            End If
            'RETURN STRING TO CALLING FUNCTION
            Staff_getDeptSubledger = lDeptSubledger
        Catch ex As Exception
            MsgBox("Error occurred in Staff_getDeptSubledger " & Err.Description)
        End Try
    End Function

    Public Function Staff_getWHlocation(ByVal pStaffID As String) As String
        Dim strSqlStr As String, strWHlocation As String = "", dsgetWHlocation As New DataSet

        Try
            strSqlStr = "SELECT WHLOCATION FROM m03Staff WHERE StaffId = '" & cls00Regional.String_Filter(pStaffID) & "' "
            dsgetWHlocation = cls00Connection.getDataSet(strSqlStr, vpConnStr)

            If dsgetWHlocation.Tables(0).Rows.Count <= 0 Then
                strWHlocation = ""
            Else
                strWHlocation = dsgetWHlocation.Tables(0).Rows(0)!WHLOCATION.ToString
            End If

            dsgetWHlocation.Clear()
            dsgetWHlocation.Dispose()
        Catch ex As Exception
            MsgBox("Error occurred in Staff_getWHlocation " & Err.Description)
        End Try
        Staff_getWHlocation = strWHlocation
    End Function

    Function Staff_Nric(ByVal vId As String, ByVal vNric As String) As Boolean
        Staff_Nric = True
        Try
            If vNric = "" Then Staff_Nric = True : Exit Function
            Dim vDs As New DataSet
            vDs = cls00Connection.getDataSet("SELECT Nric FROM m03Staff WHERE StaffId <> '" & cls00Regional.String_Filter(vId) & "' AND Nric = '" & cls00Regional.String_Filter(vNric) & "'", vpConnStr)
            If vDs.Tables(0).Rows.Count > 0 Then
                Staff_Nric = False
                Call MsgBox("NRIC " & vNric & " already exists!", vbCritical)
            Else
                Staff_Nric = True
            End If
            vDs.Clear()
            vDs.Dispose()
        Catch ex As Exception
            MsgBox("Error occurred in Staff_Nric " & Err.Description)
        End Try
    End Function

    Function Staff_FinNo(ByVal vId As String, ByVal vFinNo As String) As Boolean
        Staff_FinNo = True
        Try
            If vFinNo = "" Then Staff_FinNo = True : Exit Function
            Dim vDs As New DataSet
            vDs = cls00Connection.getDataSet("SELECT 1 FROM m03Staff WHERE StaffId <> '" & cls00Regional.String_Filter(vId) & "' AND FIN_NO = '" & cls00Regional.String_Filter(vFinNo) & "'", vpConnStr)
            If vDs.Tables(0).Rows.Count > 0 Then
                Staff_FinNo = False
                Call MsgBox("FIN No " & vFinNo & " already exists!", vbCritical)
            Else
                Staff_FinNo = True
            End If
            vDs.Clear()
            vDs.Dispose()
        Catch ex As Exception
            MsgBox("Error occurred in Staff_Nric " & Err.Description)
        End Try
    End Function

    Public Sub m03Staff_JobTypeAuthUsers(ByRef pArgArray As String(), ByRef pNumArgs As Integer)
        Try
            Dim LSsql As String, LRs03Staff As New DataSet, LSjobTypeAuthUsers As String = ""
            Dim c, ArgLen, InArg, i

            LSsql = "SELECT JobType_Auth_Users FROM m03Staff WHERE StaffID = '" & cls00Regional.String_Filter(vpStaffId) & "' "
            LRs03Staff = cls00Connection.getDataSet(LSsql)

            With LRs03Staff
                If RowCount(LRs03Staff) > 0 Then
                    pNumArgs = 0
                    If GetDsValue(LRs03Staff, "JobType_Auth_Users") <> "" Then
                        LSjobTypeAuthUsers = GetDsValue(LRs03Staff, "JobType_Auth_Users")
                        InArg = False
                        ArgLen = Len(LSjobTypeAuthUsers)
                        For i = 1 To ArgLen
                            c = Mid(LSjobTypeAuthUsers, i, 1)
                            If (c <> ";") Then
                                If Not InArg Then
                                    pNumArgs = pNumArgs + 1
                                    InArg = True
                                End If
                            Else
                                InArg = False
                            End If
                        Next i
                    End If
                    If pNumArgs > 0 Then
                        pArgArray = Split(LSjobTypeAuthUsers, ";")
                    End If
                End If
            End With
        Catch ex As Exception
            MsgBox("Error occurred in m03Staff_JobTypeAuthUsers " & Err.Description)
        End Try
    End Sub

    Function Staff_Name(ByVal vId As String) As String ' Return the Staff Name based on StaffID
        Staff_Name = ""

        Try
            Dim vRecordset As New DataSet

            vRecordset = cls00Connection.getDataSet("SELECT Name FROM m03Staff WHERE StaffId = '" & cls00Regional.String_Filter(vId) & "'")

            If RowCount(vRecordset) > 0 Then
                Staff_Name = GetDsValue(vRecordset, "Name")
            Else
                Staff_Name = ""
            End If

            vRecordset.Clear()
            vRecordset.Dispose()
        Catch ex As Exception
            MsgBox("Error occurred in Staff_Name " & Err.Description)
        End Try
    End Function

    Function Staff_getNric(ByVal vId As String) As String ' Return the Nric  based on StaffID
        Staff_getNric = ""

        Try
            Dim vRecordset As New DataSet

            vRecordset = cls00Connection.getDataSet("SELECT Nric FROM m03Staff WHERE StaffId = '" & cls00Regional.String_Filter(vId) & "'")

            If RowCount(vRecordset) > 0 Then
                Staff_getNric = GetDsValue(vRecordset, "Nric")
            Else
                Staff_getNric = ""
            End If

            vRecordset.Clear()
            vRecordset.Dispose()
        Catch ex As Exception
            MsgBox("Error occurred in Staff_getNric " & Err.Description)
        End Try
    End Function

    Public Function m03Staff_GetMobileNo(ByVal pStaffID As String) As String
        Try
            Dim LSsql As String, LRs03Staff As New DataSet
            LSsql = "SELECT * FROM m03Staff WHERE StaffID = '" & cls00Regional.String_Filter(pStaffID) & "' "
            LRs03Staff = cls00Connection.getDataSet(LSsql)
            m03Staff_GetMobileNo = ""
            If RowCount(LRs03Staff) > 0 Then
                m03Staff_GetMobileNo = GetDsValue(LRs03Staff, "TelMobile")
            End If
            LRs03Staff.Clear()
            LRs03Staff.Dispose()
        Catch ex As Exception
            MsgBox("Error occurred in m03Staff_GetMobileNo" & Err.Description)
            m03Staff_GetMobileNo = ""
        End Try
    End Function

    Public Sub m03Staff_JobTypeAuthUsers(ByRef pArgArray As Array, ByRef pNumArgs As Integer)
        Dim LSsql As String, LRs03Staff As New DataSet, LSjobTypeAuthUsers As String = ""
        Dim C As String, ArgLen As Integer, InArg As Boolean, i As Integer

        LSsql = "SELECT JobType_Auth_Users FROM m03Staff WHERE StaffID = '" & cls00Regional.String_Filter(vpStaffId) & "' "
        LRs03Staff = cls00Connection.getDataSet(LSsql)

        With LRs03Staff
            If RowCount(LRs03Staff) > 0 Then
                pNumArgs = 0
                If GetDsValue(LRs03Staff, "JobType_Auth_Users") <> "" Then
                    LSjobTypeAuthUsers = GetDsValue(LRs03Staff, "JobType_Auth_Users")
                    InArg = False
                    ArgLen = Len(LSjobTypeAuthUsers)
                    For i = 1 To ArgLen
                        C = Mid(LSjobTypeAuthUsers, i, 1)
                        If (C <> ";") Then
                            If Not InArg Then
                                pNumArgs = pNumArgs + 1
                                InArg = True
                            End If
                        Else
                            InArg = False
                        End If
                    Next i
                End If

                If pNumArgs > 0 Then
                    pArgArray = Split(LSjobTypeAuthUsers, ";").ToArray
                End If
            End If
        End With
    End Sub

    Function WorkEnqScreen_Arraylist() As ArrayList
        WorkEnqScreen_Arraylist = New ArrayList
        WorkEnqScreen_Arraylist.Add("Z-SERVICE-SUPPORT")
        WorkEnqScreen_Arraylist.Add("Z-SERVICE-SALES")
    End Function

    Function WorkEnqScreen_Exist(ByVal vWorkEnqScreen As String) As Boolean
        WorkEnqScreen_Exist = False
        If WorkEnqScreen_Arraylist.Contains(vWorkEnqScreen) = True Then
            WorkEnqScreen_Exist = True
        End If
    End Function

    Function m03Staff_WorkEnqScreen(ByVal vStaffID As String) As String
        m03Staff_WorkEnqScreen = ""
        If vStaffID <> "" Then
            Dim ds As New DataSet
            ds = cls00Connection.getDataSet("select * from m03staff where staffid='" & cls00Regional.String_Filter(vStaffID) & "'")
            If RowCount(ds) > 0 Then
                m03Staff_WorkEnqScreen = GetDsValue(ds, "WorkEnqScreen")
            End If
            ds.Clear()
            ds.Dispose()
        End If
    End Function

    Function m03Staff_EmailCompany(ByVal vStaffID As String) As String
        m03Staff_EmailCompany = ""
        If vStaffID <> "" Then
            Dim ds As New DataSet
            ds = cls00Connection.getDataSet("select * from m03staff where staffid='" & cls00Regional.String_Filter(vStaffID) & "'")
            If RowCount(ds) > 0 Then
                m03Staff_EmailCompany = GetDsValue(ds, "EmailCompany")
            End If
            ds.Clear()
            ds.Dispose()
        End If
    End Function

    Function m03staff_Department(ByVal vStaffid As String) As String
        m03staff_Department = ""
        If vStaffid = "" Then Exit Function
        Dim ds As New DataSet
        ds = cls00Connection.getDataSet("select Department from m03staff where StaffId = '" & cls00Regional.String_Filter(vStaffid) & "'")
        If RowCount(ds) > 0 Then
            m03staff_Department = GetDsValue(ds, "Department")
        End If
        ds.Clear()
        ds.Dispose()
    End Function

    Function m03staff_HRSecurityLevel(ByVal vStaffid As String) As Integer '[CHENGWENKAI]ST201305-131 1037 27052013'
        m03staff_HRSecurityLevel = 0
        If vStaffid = "" Then Exit Function
        Dim ds As New DataSet
        ds = cls00Connection.getDataSet("select HRSecurityLevel from m03staff where StaffId = '" & cls00Regional.String_Filter(vStaffid) & "'")
        If RowCount(ds) > 0 Then
            m03staff_HRSecurityLevel = Format2Value(GetDsValue(ds, "HRSecurityLevel"))
        End If
        ds.Clear()
        ds.Dispose()
    End Function

    Public Function pStaffApprovalRights(ByVal DocType As String, ByVal StaffID As String, ByVal Rights1 As String, Optional Rights2 As String = "") As Boolean
        pStaffApprovalRights = False
        Try
            Dim ds As New DataSet
            Dim sql As String = "select * from m07StaffEDocumentApproval where DocuCode = '" & cls00Regional.String_Filter(DocType) & " ' and StaffID ='" & cls00Regional.String_Filter(StaffID) & "' and (" & Rights1 & " = 1 "

            If Rights2 <> "" Then
                sql = sql & " OR  " & Rights2 & " = 1"
            End If
            sql = sql & " )"
            ds = cls00Connection.getDataSet(sql)
            If RowCount(ds) <= 0 Then
                ds.Dispose()
                Exit Function
            End If
            pStaffApprovalRights = True
        Catch ex As Exception
            MsgBox("<z00Common.pStaffApprovalRights> " & ex.Message)
        End Try
    End Function

    Function Department_Name(ByVal vId As String) As String
        Department_Name = ""

        Try
            Dim vRecordset As New DataSet

            vRecordset = cls00Connection.getDataSet("SELECT DepartmentName FROM m03Department WHERE Department = '" & cls00Regional.String_Filter(vId) & "'")

            If RowCount(vRecordset) > 0 Then
                Department_Name = GetDsValue(vRecordset, "DepartmentName")
            Else
                Department_Name = ""
            End If

            vRecordset.Clear()
            vRecordset.Dispose()
        Catch ex As Exception
            MsgBox("Error occurred in Department_Name " & Err.Description)
        End Try
    End Function

    Public Function m03Staff_AuthoriseBranch(ByVal pStaffID As String) As String
        m03Staff_AuthoriseBranch = ""
        Dim dsTmp As DataSet = cls00Connection.getDataSet("select * from m03BranchAuthoriseAccess where ContType='STAFF' And ContID=N'" & cls00Regional.String_Filter(pStaffID) & "'")
        For i = 0 To RowCount(dsTmp) - 1
            If GetDsValue(dsTmp, "BranchID", i).Trim <> "" Then m03Staff_AuthoriseBranch = m03Staff_AuthoriseBranch & "N'" & cls00Regional.String_Filter(GetDsValue(dsTmp, "BranchID", i)) & "',"
        Next
        If m03Staff_AuthoriseBranch.Length > 0 Then
            m03Staff_AuthoriseBranch = Strings.Left(m03Staff_AuthoriseBranch, m03Staff_AuthoriseBranch.Length - 1)
        End If

        dsTmp.Clear()
        dsTmp.Dispose()
    End Function

    Public Function m03Staff_StaffSignExists() As Boolean
        m03Staff_StaffSignExists = False

        If vppPathImageStaffSgn.Trim <> "" Then
            Dim path As String = vppPathImageStaffSgn
            If path.EndsWith("\") = False Then path = path & "\"
            path = path & vpStaffId & "-A.jpg"
            If System.IO.File.Exists(path) Then
                m03Staff_StaffSignExists = True
            End If
        End If

    End Function

    Public Sub SetRptDepartment()
        Dim strSql As String = "UPDATE m03Staff SET RptDepartment=Left(Main.Dept,Len(Main.Dept)-1) FROM  " & _
                                "    ( " & _
                                "        Select distinct ST2.StaffID,  " & _
                                "            ( " & _
                                "                Select IsNull(ST1.Department, '') + ';' AS [text()] " & _
                                "                From dbo.m03Staff ST1 " & _
                                "                Where ST1.StaffID = ST2.StaffID " & _
                                "                ORDER BY ST1.StaffID " & _
                                "                For XML PATH ('') " & _
                                "            ) Dept " & _
                                "        From dbo.m03Staff ST2 " & _
                                "    ) [Main] " & _
                                "WHERE Main.StaffID=m03Staff.StaffId "

        cls00Connection.UpdateData(strSql)

    End Sub

    Public Function checkIC(ByRef pNRIC As String, ByVal pICType As String, ByRef pError() As String) As Boolean
        checkIC = False
        Try
            Dim msLocal As String, MSref As String
            msLocal = Strings.Left(pICType, 1)
            'If msLocal = "" Or msLocal = " " Then txtICType.Text = "S"  [WangZhen] ST201211-000062 -do not defaul "S" when user haven't key in anything
            If IsNumeric(Strings.Left(pNRIC, 1)) And msLocal <> "F" And msLocal <> "O" And msLocal <> "W" Then pNRIC = "S" & pNRIC

            If (msLocal = "S" Or msLocal = "B" Or msLocal = "W") Then
                MSref = cls03Person.pValidIC(pNRIC)
                If MSref = "" Then
                    pError(0) = "Wrong ID/IC number!" & Chr(13) _
                            & "Length of ID/IC No. must <= 9 !"
                    pError(1) = "Check ID/IC No."
                    Exit Function
                ElseIf MSref = "@" Then
                    pError(0) = "Wrong Prefix " & Strings.Left(pNRIC, 1) & ". " & Chr(13) _
                            & "It must be ""S"" or ""T"" or ""F"" or ""G""!"
                    pError(1) = "Check ID/IC Prefix"
                    Exit Function
                ElseIf Strings.Right(pNRIC, 1) <> MSref Then
                    pError(0) = "Wrong ID/IC number!" & Chr(13) _
                            & "The reference letter is   " & MSref
                    pError(1) = "Check ID/IC No."
                    Exit Function
                End If
            End If

            checkIC = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function

End Class
