Option Explicit On

Imports System.Data.SqlClient
Imports ZLibrary
Imports System.Text.RegularExpressions

Public Class z01Setup
    Public Function DistType(ByVal pSubCode As String, ByRef pArr() As String) As Boolean
        Dim vSqlDistType As String
        Dim vDsDistType As New DataSet

        vSqlDistType = "SELECT * FROM m01DistType WHERE SubCode = '" & cls00Regional.String_Filter(pSubCode) & "' "
        vDsDistType = cls00Connection.getDataSet(vSqlDistType, vpConnStr)

        If vDsDistType.Tables(0).Rows.Count > 0 Then
            pArr(0) = vDsDistType.Tables(0).Rows(0)!RefType.ToString
            pArr(1) = vDsDistType.Tables(0).Rows(0)!CostCode.ToString
            pArr(2) = vDsDistType.Tables(0).Rows(0)!ItemCode.ToString
            pArr(3) = vDsDistType.Tables(0).Rows(0)!SubType.ToString
            pArr(4) = vDsDistType.Tables(0).Rows(0)!Application.ToString
            DistType = True
        Else
            DistType = False
        End If

        vDsDistType.Clear()
        vDsDistType.Dispose()
    End Function
    'finish
    Public Function DistType_Check(ByVal pSubCode As String, ByVal pRefType As String, ByVal pCostCode As String, ByVal pItemCode As String, ByVal pSubType As String) As Integer
        DistType_Check = 0
        Dim vSqlDistType As String
        Dim vDsDistType As New DataSet
        vSqlDistType = "SELECT * FROM M01DISTTYPE WHERE SUBCODE = '" & pSubCode & "'"
        vDsDistType = cls00Connection.getDataSet(vSqlDistType, vpConnStr)
        If vDsDistType.Tables(0).Rows.Count <= 0 Then Exit Function
        If UCase(cls00Regional.Nothing_toString(vDsDistType.Tables(0).Rows(0)!RefTypeYN)) = "Y" And pRefType = "" Then
            DistType_Check = 1
        ElseIf UCase(cls00Regional.Nothing_toString(vDsDistType.Tables(0).Rows(0)!CostCodeYN)) = "Y" And pCostCode = "" Then
            DistType_Check = 2
        ElseIf UCase(cls00Regional.Nothing_toString(vDsDistType.Tables(0).Rows(0)!ItemCodeYN)) = "Y" And pItemCode = "" Then
            DistType_Check = 3
        ElseIf UCase(cls00Regional.Nothing_toString(vDsDistType.Tables(0).Rows(0)!SubTypeYN)) = "Y" And pSubType = "" Then
            DistType_Check = 4
        Else
            DistType_Check = 0
        End If
        vDsDistType.Clear()
        vDsDistType.Dispose()
    End Function
    'finish
    Function FormLabelSetup(ByVal FieldCode As String) As String
        FormLabelSetup = ""

        Dim dsFormLabelSetup As DataSet
        dsFormLabelSetup = cls00Connection.getDataSet("SELECT * FROM M01FormLabelSetup WHERE FieldCode = '" & Trim$(cls00Regional.String_Filter(FieldCode)) & "' ", vpConnStr)
        Try
            With dsFormLabelSetup
                If .Tables(0).Rows.Count <= 0 Then
                    FormLabelSetup = ""
                Else
                    If cls00Regional.Nothing_toString(.Tables(0).Rows(0)!UserScreenLabel) <> "" Then
                        FormLabelSetup = cls00Regional.Nothing_toString(.Tables(0).Rows(0)!UserScreenLabel)
                    Else
                        FormLabelSetup = cls00Regional.Nothing_toString(.Tables(0).Rows(0)!DefExistingLabel)
                    End If
                End If
            End With
            dsFormLabelSetup.Clear()
            dsFormLabelSetup.Dispose()
        Catch ex As Exception
            MsgBox("<z01Setup.FormLabelSetup> " & ex.Message)
        End Try
    End Function
    'finish
    Function GetDistTypeYN(ByVal DsDistType As DataSet, ByVal TypeField As String, ByVal index As Integer) As Boolean
        GetDistTypeYN = True
        If DsDistType Is Nothing Then Exit Function
        If TypeField = "" Then Exit Function
        If DsDistType.Tables(0).Rows.Count <= 0 Then Exit Function
        Try
            GetDistTypeYN = IIf(Mid(cls00Regional.Nothing_toString(DsDistType.Tables(0).Rows(0).Item(TypeField)), index, 1) = "N", False, True)
        Catch ex As Exception
            MsgBox("<z01Setup.GetDistTypeYN> " & ex.Message)
        End Try
    End Function
    'finish
    Public Function CostTypeMaster_Exist(ByVal CostType As String) As Boolean
        CostTypeMaster_Exist = False
        Dim ds As New DataSet
        ds = cls00Connection.getDataSet("SELECT * FROM m01CostTypeMaster WHERE 1=1  AND  CostType ='" & cls00Regional.String_Filter(CostType) & "'")
        If RowCount(ds) > 0 Then
            CostTypeMaster_Exist = True
        Else
            CostTypeMaster_Exist = False
        End If
        ds.Clear()
        ds.Dispose()
    End Function

    Public Function IsEmail(ByVal pEmail As String) As Boolean
        Static emailExpression As New Regex("^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,4}$")

        If pEmail.Contains(";") Then
            Dim arrEmail() As String = pEmail.Split(";")
            For Each email In arrEmail
                If email.Trim = "" Then Continue For

                If emailExpression.IsMatch(email.Trim) = False Then
                    Return False
                End If
            Next
        Else
            Return emailExpression.IsMatch(pEmail)
        End If

        Return True

    End Function

    Public Function pInvalidinternalVBranch(ByVal pInternalBranch As String) As Boolean
        pInvalidinternalVBranch = False
        Try
            Using dsExist = cls00Connection.getDataSet("Select 1 From m01InternalBranch where InternalBranchID = N'" & pInternalBranch & "'")
                If RowCount(dsExist) = 0 Then
                    pInvalidinternalVBranch = True
                End If
            End Using
        Catch ex As Exception
        End Try
    End Function

End Class
