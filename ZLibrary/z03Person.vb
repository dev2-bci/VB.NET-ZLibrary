Option Explicit On

Imports System.Data.SqlClient

Public Class z03Person
    Public Function PersonId_Exist(ByVal vPerson As String) As Boolean
        Dim vpDs03PersonSel As New DataSet

        PersonId_Exist = False
        Try
            vpDs03PersonSel = cls00Connection.getDataSet("SELECT * FROM m03Person WHERE ID = '" & cls00Regional.String_Filter(vPerson) & "'", vpConnStr)

            If vpDs03PersonSel.Tables(0).Rows.Count <= 0 Then
                vpSearchItem1 = ""
                PersonId_Exist = False
            Else
                vpSearchItem1 = vpDs03PersonSel.Tables(0).Rows(0)!Name.ToString
                PersonId_Exist = True
            End If

            vpDs03PersonSel.Clear()
            vpDs03PersonSel.Dispose()
        Catch ex As Exception
            MsgBox("<z03Person.PersonId_Exist> " & ex.Message)
        End Try
    End Function

    Public Function m03Person_BirthDate(ByVal vPerson As String) As String
        Dim vpDs03PersonSel As New DataSet
        m03Person_BirthDate = ""
        Try
            vpDs03PersonSel = cls00Connection.getDataSet("SELECT * FROM m03Person WHERE ID = '" & cls00Regional.String_Filter(vPerson) & "'", vpConnStr)

            If vpDs03PersonSel.Tables(0).Rows.Count <= 0 Then
                m03Person_BirthDate = ""
            Else
                m03Person_BirthDate = vpDs03PersonSel.Tables(0).Rows(0)!DateBirth.ToString
            End If

            vpDs03PersonSel.Clear()
            vpDs03PersonSel.Dispose()
        Catch ex As Exception
            MsgBox("<z03Person.m03Person_BirthDate> " & ex.Message)
        End Try
    End Function

    Public Function InitSqlCode(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", vpConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",ID) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ','" & Mid(strSysPrefix, 11) & "')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z03Person.InitSqlCode> " & ex.Message)
        End Try
    End Function

    Public Function checkIC(ByVal Nric As String, ByVal IdType As String) As Boolean
        Dim ICNUM As String
        Dim ICref As String
        ICNUM = Trim(Nric)
        If InStr(1, "1234567890", Left(ICNUM, 1), vbBinaryCompare) <= 0 Then
            ICNUM = Right(ICNUM, Len(ICNUM) - 1)
        End If

        If ICNUM <> "" And (Left(IdType, 1) = "P" Or Left(IdType, 1) = "B") Then
            ICref = P0ValIc(ICNUM)
            If ICref = "" Then
                Call MsgBox("WRONG ID/IC NUMBER! Length of ID/IC No. must <= 9 !", vbOKOnly + vbInformation, "Check ID/IC No.")
                checkIC = False
                Exit Function
            ElseIf ICref <> Right(ICNUM, 1) Then
                Call MsgBox("WRONG ID/IC NUMBER! The reference letter is " & ICref & "!", vbOKOnly + vbInformation, "Check ID/IC No.")
                checkIC = False
                Exit Function
            End If
        End If

        checkIC = True
    End Function

    Public Function P0ValIc(ByVal LSicno As String) As String
        Try
            ' lsicno - checked ic number
            ' return back the reference letter
            Dim X, xx As Integer
            If Len(LSicno) > 9 Then
                P0ValIc = ""
            Else
                X = 1
                xx = 0
                Do While X <= 7
                    xx = Val(Mid(LSicno, X, 1)) * Val(Mid("2765432", X, 1)) + xx
                    X = X + 1
                Loop
                xx = 11 - (xx Mod 11)
                P0ValIc = Mid("ABCDEFGHIZJ", xx, 1)
            End If
            Exit Function
        Catch ex As Exception
            MsgBox("<z03Person.P0ValIc> " & ex.Message)
            P0ValIc = ""
        End Try
    End Function

    'Public Function pValidIC(ByVal LSicno As String) As String
    '    pValidIC = " "
    '    If LSicno = "" Then Exit Function
    '    ' lsicno - checked ic number
    '    ' return back the reference letter
    '    Dim X, xx As Integer
    '    Dim blnNewCheckSum As Boolean, strICPrefix As String
    '    'Declare blnNewCheckSum variable to indicate whether its new calc _
    '    'for the CheckSum means for ICNo starts with "T" or "G". The calc remain as original
    '    blnNewCheckSum = False
    '    strICPrefix = ""
    '    strICPrefix = Left(LSicno, 1)
    '    If IsNumeric(strICPrefix) = True Then
    '        strICPrefix = "S"
    '    Else
    '        LSicno = Mid(LSicno, 2, Len(LSicno) - 1)
    '    End If

    '    If strICPrefix = "T" Or strICPrefix = "G" Or strICPrefix = "S" Or strICPrefix = "F" Then
    '        If strICPrefix = "T" Or strICPrefix = "G" Then blnNewCheckSum = True

    '    Else
    '        strICPrefix = "@"
    '    End If

    '    If Len(LSicno) > 9 Then
    '        pValidIC = ""
    '    ElseIf strICPrefix = "@" Then
    '        pValidIC = "@"
    '    Else
    '        X = 1
    '        xx = 0
    '        Do While X <= 7
    '            xx = Val(Mid(LSicno, X, 1)) * Val(Mid("2765432", X, 1)) + xx
    '            X = X + 1
    '        Loop
    '        If blnNewCheckSum = True Then xx = xx + 4
    '        xx = 11 - (xx Mod 11)

    '        If strICPrefix = "T" Or strICPrefix = "S" Then
    '            pValidIC = Mid("ABCDEFGHIZJ", xx, 1)
    '        ElseIf strICPrefix = "F" Or strICPrefix = "G" Then
    '            pValidIC = Mid("KLMNPQRTUW", xx, 1)
    '        Else
    '            pValidIC = ""
    '        End If
    '    End If

    'End Function


    Public Function pValidIC(ByVal LSicno As String) As String
        pValidIC = " "
        If LSicno = "" Then Exit Function
        ' lsicno - checked ic number
        ' return back the reference letter
        Dim X, xx As Integer
        Dim blnNewCheckSum As Boolean, strICPrefix As String
        'Declare blnNewCheckSum variable to indicate whether its new calc _
        'for the CheckSum means for ICNo starts with "T" or "G". The calc remain as original
        blnNewCheckSum = False
        strICPrefix = ""
        strICPrefix = Left(LSicno, 1)
        If IsNumeric(strICPrefix) = True Then
            strICPrefix = "S"
        Else
            LSicno = Mid(LSicno, 2, Len(LSicno) - 1)
        End If

        If strICPrefix = "T" Or strICPrefix = "G" Or strICPrefix = "S" Or strICPrefix = "F" Then
            If strICPrefix = "T" Or strICPrefix = "G" Then blnNewCheckSum = True

        Else
            strICPrefix = "@"
        End If

        If Len(LSicno) > 9 Then
            pValidIC = ""
        ElseIf strICPrefix = "@" Then
            pValidIC = "@"
        Else
            X = 1
            xx = 0
            Do While X <= 7
                xx = Val(Mid(LSicno, X, 1)) * Val(Mid("2765432", X, 1)) + xx
                X = X + 1
            Loop
            If blnNewCheckSum = True Then xx = xx + 4
            '+1 Due To Mid Start From Index 1
            xx = (xx Mod 11) + 1

            If strICPrefix = "T" Or strICPrefix = "S" Then
                pValidIC = Mid("JZIHGFEDCBA", xx, 1)
            ElseIf strICPrefix = "F" Or strICPrefix = "G" Then
                pValidIC = Mid("XWUTRQPNMLK", xx, 1)
            Else
                pValidIC = ""
            End If
        End If

    End Function
    'finish
    Function Person_Nric(ByVal vId As String, ByVal vNric As String) As Boolean
        Try
            If vNric = "" Then
                Person_Nric = True
                Exit Function
            End If
            Dim vds As New DataSet
            vds = cls00Connection.getDataSet("SELECT Nric FROM m03Person WHERE Id <> '" & cls00Regional.String_Filter(vId) & "' AND Nric = '" & cls00Regional.String_Filter(vNric) & "'", vpConnStr)
            If vds.Tables(0).Rows.Count > 0 Then
                Person_Nric = False
                Call MsgBox("Person NRIC is DUPLICATE!", vbCritical)
            Else
                Person_Nric = True
            End If
            vds.Clear()
            vds.Dispose()
        Catch ex As Exception
            MsgBox("<z03Person.Person_Nric> " & ex.Message)
            Person_Nric = True
        End Try
    End Function
    'finish
    Function Person_PriceGroup(ByVal vPerson As String) As String
        Try
            Person_PriceGroup = ""
            Dim vpRs03PersonSel As New DataSet

            vpRs03PersonSel = cls00Connection.getDataSet("SELECT * FROM m03Person WHERE ID = '" & cls00Regional.String_Filter(vPerson) & "'")

            If RowCount(vpRs03PersonSel) > 0 Then
                Person_PriceGroup = GetDsValue(vpRs03PersonSel, "PriceGroup")
            End If
            vpRs03PersonSel.Clear()
            vpRs03PersonSel.Dispose()
        Catch ex As Exception
            Person_PriceGroup = ""
            MsgBox("<z03Person.Person_PriceGroup> " & ex.Message)
        End Try
    End Function
    Function Person_SoPriceGroup(ByVal vPerson As String) As String
        Try
            Person_SoPriceGroup = ""
            Dim vpRs03PersonSel As New DataSet

            vpRs03PersonSel = cls00Connection.getDataSet("SELECT * FROM m03Person WHERE ID = '" & cls00Regional.String_Filter(vPerson) & "'")

            If RowCount(vpRs03PersonSel) > 0 Then
                Person_SoPriceGroup = GetDsValue(vpRs03PersonSel, "SoPriceGroup")
            End If
            vpRs03PersonSel.Clear()
            vpRs03PersonSel.Dispose()
        Catch ex As Exception
            Person_SoPriceGroup = ""
            MsgBox("<z03Person.Person_SoPriceGroup> " & ex.Message)
        End Try
    End Function

    Function GetPerson_NRIC(ByVal vPerson As String) As String
        Try
            GetPerson_NRIC = ""
            Dim vpRs03PersonSel As New DataSet

            vpRs03PersonSel = cls00Connection.getDataSet("SELECT * FROM m03Person WHERE ID = '" & cls00Regional.String_Filter(vPerson) & "'")

            If RowCount(vpRs03PersonSel) > 0 Then
                GetPerson_NRIC = GetDsValue(vpRs03PersonSel, "NRIC")
            End If
            vpRs03PersonSel.Clear()
            vpRs03PersonSel.Dispose()
        Catch ex As Exception
            GetPerson_NRIC = ""
            MsgBox("<z03Person.GetPerson_NRIC> " & ex.Message)
        End Try
    End Function

    Function GetPerson_NAME(ByVal vPerson As String) As String
        Try
            GetPerson_NAME = ""
            Dim vpRs03PersonSel As New DataSet

            vpRs03PersonSel = cls00Connection.getDataSet("SELECT * FROM m03Person WHERE ID = '" & cls00Regional.String_Filter(vPerson) & "'")

            If RowCount(vpRs03PersonSel) > 0 Then
                GetPerson_NAME = GetDsValue(vpRs03PersonSel, "NAME")
            End If
            vpRs03PersonSel.Clear()
            vpRs03PersonSel.Dispose()
        Catch ex As Exception
            GetPerson_NAME = ""
            MsgBox("<z03Person.GetPerson_NRIC> " & ex.Message)
        End Try
    End Function
    Public Function GetArCurrency(ByVal vPerson As String) As String
        GetArCurrency = ""
        Try
            Dim strsql = "SELECT * FROM m03Person WHERE Id = '" & cls00Regional.String_Filter(vPerson) & "' "
            Using dsTemp As DataSet = cls00Connection.getDataSet(strsql, vpConnStr)
                If RowCount(dsTemp) > 0 Then
                    GetArCurrency = GetDsValue(dsTemp, "ArCurrency")
                End If
            End Using
        Catch ex As Exception
            MsgBox("<z03Person.GetInChargeID> " & ex.Message)
        End Try
    End Function

    Public Function AddPersonToSubcompany(ByVal pCode As Decimal) As Boolean
        AddPersonToSubcompany = False
        Try
            Dim sqlField As String = GetDsValue(cls00Connection.getDataSet("select stuff((select ',' + COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'm03Person' AND COLUMN_NAME Not In ('Code','EntryStaff','EntryDate','LastEditStaff','LastEditDate') for xml path('')), 1, 1, '') AS FieldName"), "FieldName")
            Dim ContactSyncCompanyNo = cls00Common.pGetFiledValue("m03ContactsSetup", "ContactSyncCompanyNo", "1", "1", vpConnStr)
            Dim arryCompanyNo As String() = ContactSyncCompanyNo.Split(",")
            Dim code As Decimal = 0
            arryCompanyNo = Split(Join(arryCompanyNo, ","), ",")
            For Each companyNo As String In arryCompanyNo
                If companyNo = "" Then Continue For
                cls00Connection.setConnStr(vpSqlServer, companyNo)

                cls00Connection.UpdateData("Insert Into m03Person (" & sqlField & ",EntryStaff,EntryDate,LastEditStaff,LastEditDate) 
                                            Select " & sqlField & ", '" & cls00Regional.String_Filter(vpStaffId) & "', GETDATE(),'" & cls00Regional.String_Filter(vpStaffId) & "',GETDATE() From " & vpSqlDatabase & ".dbo.m03Person Where code = " & pCode, vpConnStrComp)
                Using ds As DataSet = cls00Connection.getDataSet("Select ID from " & vpSqlDatabase & ".dbo.m03Person Where code = " & pCode, vpConnStr)
                    code = Val(cls00Common.pGetFiledValue("m03Person", "Code", "ID", GetDsValue(ds, "ID"), vpConnStrComp))
                End Using
                Call Z03Contacts.m03PersonSync(code, vpConnStrComp)
            Next
            AddPersonToSubcompany = True
            cls00Connection.setConnStr(vpSqlServer, vpCompanyNo)
        Catch ex As Exception
            MsgBox("<z03Person.AddPersonToSubcompany> " & ex.Message)
        End Try
    End Function
End Class
