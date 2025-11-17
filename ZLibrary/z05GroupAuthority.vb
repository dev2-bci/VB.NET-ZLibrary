Option Explicit On

Imports System.Data.SqlClient

Public Class z05GroupAuthority
    Public Function GroupAuthority_Retrieve(ByVal pAuthority As String) As String
        'Dim strSql As String
        'Dim drAuthority As SqlDataReader, conn As New SqlConnection
        'Dim drAuthorityZW As SqlDataReader, conn2 As New SqlConnection
        'Dim drAuthoritySecond As SqlDataReader, connSecond As New SqlConnection

        GroupAuthority_Retrieve = ""
        'strSql = "SELECT * FROM m05GroupAuthority WHERE GroupAuthority = '" & cls00Regional.String_Filter(pAuthority) & "' "
        'cls00Connection.SqlConnect(conn, vpConnStr)
        'drAuthority = cls00Connection.getDataReader(strSql, conn)

        'If drAuthority Is Nothing = True Or drAuthority.HasRows = False Then
        '    vpGroupAuthority = "GUEST"
        '    Exit Function
        'Else
        '    strSql = "SELECT * FROM m05GroupAuthorityZW WHERE GroupAuthorityZW = '" & cls00Regional.String_Filter(pAuthority) & "' "
        '    cls00Connection.SqlConnect(conn2, vpConnStr)
        '    drAuthorityZW = cls00Connection.getDataReader(strSql, conn2)
        '    strSql = "SELECT * FROM m05GroupAuthority2 WHERE GroupAuthority2 = '" & cls00Regional.String_Filter(pAuthority) & "' "
        '    cls00Connection.SqlConnect(connSecond, vpConnStr)
        '    drAuthoritySecond = cls00Connection.getDataReader(strSql, connSecond)
        'End If

        'Try
        '    'm05GroupAuthority
        '    Call GroupAuthority_Retrieve1(drAuthority)
        '    Call GroupAuthority_Retrieve2(drAuthority)
        '    Call GroupAuthority_Retrieve3(drAuthority)
        '    Call GroupAuthority_Retrieve4(drAuthority)
        '    Call GroupAuthority_Retrieve5(drAuthority)
        '    Call GroupAuthority_Retrieve6(drAuthority)
        '    'm05GroupAuthorityZW
        '    If drAuthorityZW.HasRows Then Call GroupAuthority_Retrieve7ZW(drAuthorityZW)
        '    'm05GroupAuthority2
        '    If drAuthoritySecond.HasRows Then Call GroupAuthority_Retrieve8(drAuthoritySecond)

        'Catch ex As Exception
        '    MsgBox("<z05GroupAuthority.GroupAuthority_Retrieve> " & ex.Message)
        'End Try
    End Function

    Public Function GroupAuthority_GetAuthority(ByVal pAuthorityTable As String, ByVal pAuthorityGroup As String, ByVal pAuthority As String) As Boolean
        GroupAuthority_GetAuthority = False

        Try
            Dim GroupAuthority As String = ""
            Select Case pAuthorityTable.ToUpper
                Case "M05GROUPAUTHORITY"
                    GroupAuthority = "GroupAuthority"
                Case "M05GROUPAUTHORITY2"
                    GroupAuthority = "GroupAuthority2"
                Case "M05GROUPAUTHORITY3"
                    GroupAuthority = "GroupAuthority3"
                Case "M05GROUPAUTHORITYZW"
                    GroupAuthority = "GroupAuthorityZW"
            End Select
            Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT " & pAuthority & " FROM " & pAuthorityTable & " WHERE " & GroupAuthority & "='" & cls00Regional.String_Filter(pAuthorityGroup) & "' ")
            If RowCount(dsTmp) > 0 Then
                GroupAuthority_GetAuthority = CBool(IIf(GetDsValue(dsTmp, pAuthority) = "", False, GetDsValue(dsTmp, pAuthority)))
            End If

            dsTmp.Clear()
            dsTmp.Dispose()
        Catch ex As Exception
        End Try
    End Function

    Public Function GroupAuthority_GetAuthority_CHH(ByVal pAuthorityGroup As String, ByVal pAuthority As String) As Boolean
        GroupAuthority_GetAuthority_CHH = False

        Try
            Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m05GroupAuthority_CHH WHERE GroupAuthority='" & cls00Regional.String_Filter(pAuthorityGroup) & "' " &
                                                              "AND AuthorityType='" & cls00Regional.String_Filter(pAuthority) & "' ")
            If RowCount(dsTmp) > 0 Then
                GroupAuthority_GetAuthority_CHH = CBool(IIf(GetDsValue(dsTmp, "AuthorityValue") = "", False, GetDsValue(dsTmp, "AuthorityValue")))
            End If

            dsTmp.Clear()
            dsTmp.Dispose()
        Catch ex As Exception
        End Try
    End Function

    Public Function GroupAuthority_GetAuthority_SubCode(ByVal pAuthorityGroup As String, ByVal pSubCode As String, ByVal pDocType As String) As Boolean
        GroupAuthority_GetAuthority_SubCode = False

        Try
            Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m05GroupAuthority_SubCode WHERE GroupAuthority='" & cls00Regional.String_Filter(pAuthorityGroup) & "' " &
                                                              "AND SubCode='" & cls00Regional.String_Filter(pSubCode) & "' AND DocType='" & cls00Regional.String_Filter(pDocType) & "' ")
            If RowCount(dsTmp) > 0 Then
                GroupAuthority_GetAuthority_SubCode = CBool(IIf(GetDsValue(dsTmp, "IsAccessible") = "", False, GetDsValue(dsTmp, "IsAccessible")))
            End If

            dsTmp.Clear()
            dsTmp.Dispose()
        Catch ex As Exception
        End Try
    End Function

#Region "Group Authority Module 01,02,03,04"
    Private Sub GroupAuthority_Retrieve1(ByVal pDrAuthority As SqlDataReader)
        ' 01 Z-SETUP
        ' ==============
        vpSec0101 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0101"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0101"))))
        vpSec0101Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0101Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0101Add"))))
        vpSec0101Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0101Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0101Edit"))))
        vpSec0101Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0101Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0101Delete"))))

        vpSec0102Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0102Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0102Add"))))
        vpSec0102Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0102Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0102Edit"))))
        vpSec0102Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0102Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0102Delete"))))

        ' 02 Z-ACCOUNTS
        ' ==============
        vpSec0201 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0201"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0201"))))

        ' 0202-Bank Module
        vpSec0202 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0202"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0202"))))
        vpSec0202Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0202Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0202Add"))))
        vpSec0202Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0202Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0202Edit"))))
        vpSec0202Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0202Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0202Delete"))))
        vpSec0202Clear = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0202Clear"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0202Clear"))))
        vpSec0202LockClear = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0202LockClear"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0202LockClear"))))
        vpSec0202ResetClear = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0202ResetClear"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0202ResetClear"))))
        vpSec0202Trans = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0202Trans"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0202Trans"))))
        vpSec0202TransEdit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0202TransEdit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0202TransEdit"))))
        vpSec0202TrustRecv = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0202TrustRecv"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0202TrustRecv"))))


        ' 0203-Journal Voucher
        vpSec0203 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0203"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0203"))))
        vpSec0203Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0203Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0203Add"))))
        vpSec0203Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0203Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0203Edit"))))
        vpSec0203EditDate = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0203EditDate"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0203EditDate"))))
        vpSec0203Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0203Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0203Delete"))))
        vpSec0203GlGo = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0203GlGo"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0203GlGo"))))
        vpSec0203GlUnGo = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0203GlUnGo"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0203GlUnGo"))))
        vpSec0203Print = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0203Print"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0203Print"))))
        vpSec0203Change = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0203Change"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0203Change"))))
        vpSec0203Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0203Reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0203Reverse"))))
        vpSec0203Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0203Update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0203Update"))))

        ' 0204-Payable Invoice
        vpSec0204 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0204"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0204"))))
        vpSec0204Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0204Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0204Add"))))
        vpSec0204Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0204Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0204Edit"))))
        vpSec0204EditDate = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0204EditDate"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0204EditDate"))))
        vpSec0204Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0204Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0204Delete"))))
        vpSec0204GlGo = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0204GlGo"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0204GlGo"))))
        vpSec0204GlUnGo = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0204GlUnGo"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0204GlUnGo"))))
        vpSec0204Change = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0204Change"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0204Change"))))
        vpSec0204Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0204Reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0204Reverse"))))
        vpSec0204Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0204Update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0204Update"))))

        ' 0205-Payment Voucher
        vpSec0205 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205"))))
        vpSec0205Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205Add"))))
        vpSec0205Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205Edit"))))
        vpSec0205EditHeader = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205EditHeader"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205EditHeader"))))
        vpSec0205EditDate = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205EditDate"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205EditDate"))))
        vpSec0205Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205Delete"))))
        vpSec0205BankIn = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205BankIn"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205BankIn"))))
        vpSec0205BankOut = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205BankOut"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205BankOut"))))
        vpSec0205BankDate = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205BankDate"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205BankDate"))))
        vpSec0205GlGo = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205GlGo"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205GlGo"))))
        vpSec0205GlUnGo = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205GlUnGo"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205GlUnGo"))))
        vpSec0205Print = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205Print"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205Print"))))
        vpSec0205Change = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205Change"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205Change"))))
        vpSec0205Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205Reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205Reverse"))))
        vpSec0205Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205Update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205Update"))))
        vpSec0205ReturnCheque = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205ReturnCheque"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205ReturnCheque"))))
        vpSec0205CF = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205CF"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205CF"))))

        ' 0206-Receipt Voucher
        vpSec0206 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206"))))
        vpSec0206Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206Add"))))
        vpSec0206Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206Edit"))))
        vpSec0206EditHeader = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206EditHeader"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206EditHeader"))))
        vpSec0206EditDate = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206EditDate"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206EditDate"))))
        vpSec0206Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206Delete"))))
        vpSec0206BankIn = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206BankIn"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206BankIn"))))
        vpSec0206BankOut = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206BankOut"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206BankOut"))))
        vpSec0206BankDate = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206BankDate"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206BankDate"))))
        vpSec0206GlGo = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206GlGo"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206GlGo"))))
        vpSec0206GlUnGo = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206GlUnGo"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206GlUnGo"))))
        vpSec0206Print = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206Print"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206Print"))))
        vpSec0206Change = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206Change"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206Change"))))
        vpSec0206Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206Reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206Reverse"))))
        vpSec0206Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206Update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206Update"))))
        vpSec0206POScontra = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206POScontra"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206POScontra"))))
        vpSec0206ReturnCheque = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206ReturnCheque"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206ReturnCheque"))))
        vpSec0206Repo = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206Repo"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206Repo"))))
        vpSec0206PrintOpen = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206PrintOpen"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206PrintOpen"))))
        vpSec0206Blacklist = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206Blacklist"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206Blacklist"))))
        vpSec0206Outstanding = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206Outstanding"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206Outstanding"))))
        vpSec0206EditCustomer = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206EditCustomer"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206EditCustomer"))))
        vpSec0206EditComment = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206EditComment"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206EditComment"))))
        vpSec0206EditMemo = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206EditMemo"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206EditMemo"))))
        vpSec0206ViewAll = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206ViewAll"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206ViewAll"))))
        vpSec0207Confirm = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Confirm"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Confirm"))))
        vpSec0207SMS = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207SMS"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207SMS"))))
        vpSec0207DeliveryArr = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207DeliveryArr"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207DeliveryArr"))))
        vpSec0207PackingList = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207PackingList"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207PackingList")))) '[jiancheng] 20130902 ST201308-112

        ' 0207-Sales Invoice
        vpSec0207 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207"))))
        vpSec0207Insert = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Insert"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Insert"))))
        vpSec0207Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Add"))))
        vpSec0207Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Edit"))))
        vpSec0207EditDate = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207EditDate"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207EditDate"))))
        vpSec0207Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Delete"))))
        vpSec0207GlGo = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207GlGo"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207GlGo"))))
        vpSec0207GlUnGo = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207GlUnGo"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207GlUnGo"))))
        vpSec0207Print = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Print"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Print"))))
        vpSec0207Change = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Change"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Change"))))
        vpSec0207Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Reverse"))))
        vpSec0207Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Update"))))
        vpSec0207ViewPrice = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207ViewPrice"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207ViewPrice"))))
        vpSec0207ViewCost = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207ViewCost"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207ViewCost"))))
        vpSec0207BelowCost = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207BelowCost"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207BelowCost"))))
        vpSec0207EditCost = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207EditCost"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207EditCost"))))
        vpSec0207Reprint = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Reprint"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Reprint"))))
        vpSec0207ViewAll = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207ViewAll"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207ViewAll"))))


        vpSec0207Add_CN = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Add_CN"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Add_CN"))))
        vpSec0207Det_NEG = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Det_NEG"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Det_NEG"))))
        vpSec0207Update_CN = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Update_CN"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Update_CN"))))
        vpSec0207Reverse_CN = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Reverse_CN"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Reverse_CN"))))
        vpSec0207Print_CN = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Print_CN"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Print_CN"))))
        vpSec0207PrintOpen = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207PrintOpen"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207PrintOpen"))))
        vpSec0207PrintOpen_CN = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207PrintOpen_CN"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207PrintOpen_CN"))))
        vpSec0207PrintPost = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207PrintPost"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207PrintPost"))))
        vpSec0207PrintOthers = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207PrintOthers"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207PrintOthers"))))
        vpSec0207PrintOthers_CN = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207PrintOthers_CN"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207PrintOthers_CN"))))
        vpSec0207ExcludeFromPOPlanner = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207ExcludeFromPOPlanner"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207ExcludeFromPOPlanner"))))

        ' 0208-General Ledger Types
        vpSec0208 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0208"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0208"))))
        vpSec0208Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0208Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0208Add"))))
        vpSec0208Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0208Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0208Edit"))))
        vpSec0208Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0208Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0208Delete"))))

        ' 0209-Chart Of Accounts
        vpSec0209 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0209"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0209"))))
        vpSec0209Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0209Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0209Add"))))
        vpSec0209Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0209Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0209Edit"))))
        vpSec0209Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0209Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0209Delete"))))
        vpSec0209Trans = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0209Trans"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0209Trans"))))

        ' 0210-Reference Monitor
        vpSec0210 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0210"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0210"))))
        vpSec0210Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0210Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0210Add"))))
        vpSec0210Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0210Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0210Edit"))))
        vpSec0210Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0210Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0210Delete"))))
        vpSec0210Trans = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0210Trans"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0210Trans"))))

        ' 0211-Currency Rate Table
        vpSec0211 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0211"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0211"))))
        vpSec0211Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0211Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0211Add"))))
        vpSec0211Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0211Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0211Edit"))))
        vpSec0211Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0211Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0211Delete"))))

        ' 0212-Accounting / Calendar Period and GST
        vpSec0212 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0212"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0212"))))
        vpSec0212Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0212Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0212Add"))))
        vpSec0212Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0212Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0212Edit"))))
        vpSec0212Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0212Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0212Delete"))))

        ' 0213-Reports
        vpSec0213 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213"))))
        vpSec0213AR = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213AR"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213AR"))))
        vpSec0213OSAR = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213OSAR"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213OSAR"))))
        vpSec0213AP = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213AP"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213AP"))))
        vpSec0213GL = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213GL"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213GL"))))
        vpSec0213JV = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213JV"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213JV"))))
        vpSec0213REFMON = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213REFMON"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213REFMON"))))
        vpSec0213RV = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213RV"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213RV"))))
        vpSec0213PV = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213PV"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213PV"))))
        vpSec0213GST = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213GST"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213GST"))))
        vpSec0213BANK = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213BANK"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213BANK"))))
        vpSec0213SUPPORT = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213SUPPORT"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213SUPPORT"))))
        vpSec0213PO = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213PO"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213PO"))))
        vpSec0213RO = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213RO"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213RO"))))
        vpSec0213SALES = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213SALES"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213SALES"))))
        vpSec0213COLLECT = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213COLLECT"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213COLLECT"))))
        vpSec0213GRAPH = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213GRAPH"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0213GRAPH"))))

        ' 0214-GL Batch Processing
        vpSec0214 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0214"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0214"))))

        ' 0215-Period Balance
        vpSec0215 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0215"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0215"))))

        ' 0218-Purchase Order
        vpSec0218 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0218"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0218"))))
        vpSec0218Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0218Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0218Add"))))
        vpSec0218Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0218Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0218Edit"))))
        vpSec0218Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0218Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0218Delete"))))
        vpSec0218Print = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0218Print"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0218Print"))))
        vpSec0218Change = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0218Change"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0218Change"))))
        vpSec0218Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0218Reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0218Reverse"))))
        vpSec0218Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0218Update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0218Update"))))

        ' 0219-
        vpSec0219 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0219"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0219"))))

        ' 0220-
        vpSec0220 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0220"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0220"))))

        ' 0221-Mass Update
        vpSec0221 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0221"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0221"))))

        ' 0222-Mass Bank
        vpSec0222 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0222"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0222"))))

        ' 0223-Account Closing
        vpSec0223 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0223"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0223"))))

        ' 0224-Rental Purchase Order
        vpSec0224 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0224"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0224"))))
        vpSec0224Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0224Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0224Add"))))
        vpSec0224Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0224Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0224Edit"))))
        vpSec0224Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0224Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0224Delete"))))
        vpSec0224Print = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0224print"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0224print"))))
        vpSec0224Change = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0224Change"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0224Change"))))

        ' 0225-Account Reopen
        vpSec0225 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0225"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0225"))))

        ' 0226-
        vpSec0226 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0226"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0226"))))
        vpSec0226Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0226Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0226Add"))))
        vpSec0226Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0226Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0226Edit"))))
        vpSec0226Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0226Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0226Delete"))))

        ' 0227-Purchase Requisition
        vpSec0227 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0227"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0227"))))
        vpSec0227Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0227Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0227Add"))))
        vpSec0227Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0227Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0227Edit"))))
        vpSec0227Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0227Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0227Delete"))))
        vpSec0227Print = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0227Print"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0227Print"))))
        vpSec0227Change = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0227Change"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0227Change"))))
        vpSec0227Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0227Reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0227Reverse"))))
        vpSec0227Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0227Update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0227Update"))))

        ' 03 Z-CONTACTS
        ' ==============
        vpSec0301 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0301"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0301"))))

        ''33 I-EATS
        'vpSec3301 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3301"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3301"))))
        'vpSec3302 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302"))))
        'vpSec3303 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3303"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3303"))))
        'vpSec3304 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3304"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3304"))))
        'vpSec3305 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3305"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3305"))))
        'vpSec3306 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3306"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3306"))))
        'vpSec3307 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3307"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3307"))))
        'vpSec3308 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3308"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3308"))))



        ' 0302-Company
        vpSec0302 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302"))))
        vpSec0302Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302Add"))))
        vpSec0302Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302Edit"))))
        vpSec0302EditAcct = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302EditAcct"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302EditAcct"))))
        vpSec0302Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302Delete"))))
        vpSec0302Print = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302Print"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302Print"))))
        vpSec0302ImportExcel = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302ImportExcel"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302ImportExcel"))))
        vpSec0302Trans = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302Trans"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302Trans"))))
        vpSec0302Notes = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302Notes"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302Notes"))))
        vpSec0302Change = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302Change"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302Change"))))
        'vpSec0302ViewAll = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302ViewAll"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302ViewAll"))))
        vpSec0302ViewAll = IIf(GetDrValue(pDrAuthority, "x0302ViewAll") = "", False, GetDrValue(pDrAuthority, "x0302ViewAll"))
        vpSec0302CustomerStatement = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302CustomerStatement"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302CustomerStatement"))))
        vpSec0302ViewCustomer = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302ViewCustomer"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302ViewCustomer"))))
        vpSec0302ViewSupplier = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302ViewSupplier"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302ViewSupplier"))))
        vpSec0302ViewPrivate = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302ViewPrivate"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302ViewPrivate"))))

        ' 0303-Person
        vpSec0303 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0303"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0303"))))
        vpSec0303Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0303Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0303Add"))))
        vpSec0303Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0303Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0303Edit"))))
        vpSec0303Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0303Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0303Delete"))))
        vpSec0303Print = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0303Print"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0303Print"))))
        vpSec0303ChSt = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0303ChSt"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0303ChSt"))))
        vpSec0303ImportExcel = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0303ImportExcel"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0303ImportExcel"))))
        vpSec0303Trans = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0303Trans"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0303Trans"))))
        vpSec0303Notes = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0303Notes"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0303Notes"))))
        vpSec0303ViewCustomer = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0303ViewCustomer"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0303ViewCustomer"))))
        vpSec0303ViewSupplier = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0303ViewSupplier"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0303ViewSupplier"))))
        vpSec0303ViewPrivate = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0303ViewPrivate"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0303ViewPrivate"))))

        ' 0304-Staff
        vpSec0304 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0304"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0304"))))
        vpSec0304Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0304Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0304Add"))))
        vpSec0304Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0304Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0304Edit"))))
        vpSec0304Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0304Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0304Delete"))))
        vpSec0304Trans = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0304Trans"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0304Trans"))))
        vpSec0304Security = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0304Security"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0304Security"))))

        ' 0305-Reports
        vpSec0305 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0305"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0305"))))
        ' 0306-ContactMaster
        vpSec0306 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0306"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0306"))))

        ' 04 
        ' ==============
        vpSec0401 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0401"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0401"))))

        vpSec0402 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0402"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0402"))))
        vpSec0402Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0402Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0402Add"))))
        vpSec0402Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0402Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0402Edit"))))
        vpSec0402Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0402Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0402Delete"))))
        vpSec0402Status = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0402Status"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0402Status"))))
        vpSec0402Borrow = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0402Borrow"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0402Borrow"))))
        vpSec0402Return = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0402Return"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0402Return"))))

        vpSec0403 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0403"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0403"))))
        vpSec0403Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0403Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0403Add"))))
        vpSec0403Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0403Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0403Edit"))))
        vpSec0403Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0403Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0403Delete"))))

        vpSec0404 = False


    End Sub
#End Region

#Region "Group Authority Module 05,06,07,08,09"
    Private Sub GroupAuthority_Retrieve2(ByVal pDrAuthority As SqlDataReader)
        ' 05 Z-WHEELS
        ' ============
        'vpSec0501 = Reserved for ZWheels

        ' 06 Z-PROSPECT
        ' ==============
        vpSec0601 = IIf(GetDrValue(pDrAuthority, "x0601") = "", False, GetDrValue(pDrAuthority, "x0601"))

        vpSec0602 = IIf(GetDrValue(pDrAuthority, "x0602") = "", False, GetDrValue(pDrAuthority, "x0602"))
        vpSec0602Add = IIf(GetDrValue(pDrAuthority, "x0602Add") = "", False, GetDrValue(pDrAuthority, "x0602Add"))
        vpSec0602Edit = IIf(GetDrValue(pDrAuthority, "x0602Edit") = "", False, GetDrValue(pDrAuthority, "x0602Edit"))
        vpSec0602Delete = IIf(GetDrValue(pDrAuthority, "x0602Delete") = "", False, GetDrValue(pDrAuthority, "x0602Delete"))
        vpSec0602Status = IIf(GetDrValue(pDrAuthority, "x0602Status") = "", False, GetDrValue(pDrAuthority, "x0602Status"))
        vpSec0602Document = IIf(GetDrValue(pDrAuthority, "x0602Document") = "", False, GetDrValue(pDrAuthority, "x0602Document"))
        vpSec0602Event = IIf(GetDrValue(pDrAuthority, "x0602Event") = "", False, GetDrValue(pDrAuthority, "x0602Event"))
        vpSec0602ViewAll = IIf(GetDrValue(pDrAuthority, "x0602ViewAll") = "", False, GetDrValue(pDrAuthority, "x0602ViewAll"))

        vpSec0603 = IIf(GetDrValue(pDrAuthority, "x0603") = "", False, GetDrValue(pDrAuthority, "x0603"))

        vpSec0604 = IIf(GetDrValue(pDrAuthority, "x0604") = "", False, GetDrValue(pDrAuthority, "x0604"))

        vpSec0605 = IIf(GetDrValue(pDrAuthority, "x0605") = "", False, GetDrValue(pDrAuthority, "x0605"))
        vpSec0605Add = IIf(GetDrValue(pDrAuthority, "x0605Add") = "", False, GetDrValue(pDrAuthority, "x0605Add"))
        vpSec0605Edit = IIf(GetDrValue(pDrAuthority, "x0605Edit") = "", False, GetDrValue(pDrAuthority, "x0605Edit"))
        vpSec0605Delete = IIf(GetDrValue(pDrAuthority, "x0605Delete") = "", False, GetDrValue(pDrAuthority, "x0605Delete"))
        vpSec0605Status = IIf(GetDrValue(pDrAuthority, "x0605Status") = "", False, GetDrValue(pDrAuthority, "x0605Status"))
        vpSec0605Update = IIf(GetDrValue(pDrAuthority, "x0605Update") = "", False, GetDrValue(pDrAuthority, "x0605Update"))
        vpSec0605Reverse = IIf(GetDrValue(pDrAuthority, "x0605Reverse") = "", False, GetDrValue(pDrAuthority, "x0605Reverse"))
        vpSec0606 = IIf(GetDrValue(pDrAuthority, "x0606") = "", False, GetDrValue(pDrAuthority, "x0606"))
        vpSec0606Add = IIf(GetDrValue(pDrAuthority, "x0606Add") = "", False, GetDrValue(pDrAuthority, "x0606Add"))
        vpSec0606Edit = IIf(GetDrValue(pDrAuthority, "x0606Edit") = "", False, GetDrValue(pDrAuthority, "x0606Edit"))
        vpSec0606Delete = IIf(GetDrValue(pDrAuthority, "x0606Delete") = "", False, GetDrValue(pDrAuthority, "x0606Delete"))

        vpSec0253 = IIf(GetDrValue(pDrAuthority, "x0253") = "", False, GetDrValue(pDrAuthority, "x0253"))
        vpSec0253Add = IIf(GetDrValue(pDrAuthority, "x0253Add") = "", False, GetDrValue(pDrAuthority, "x0253Add"))
        vpSec0253Edit = IIf(GetDrValue(pDrAuthority, "x0253Edit") = "", False, GetDrValue(pDrAuthority, "x0253Edit"))
        vpSec0253Insert = IIf(GetDrValue(pDrAuthority, "x0253Insert") = "", False, GetDrValue(pDrAuthority, "x0253Insert"))
        vpSec0253CHST = IIf(GetDrValue(pDrAuthority, "x0253CHST") = "", False, GetDrValue(pDrAuthority, "x0253CHST"))
        vpSec0253Update = IIf(GetDrValue(pDrAuthority, "x0253Update") = "", False, GetDrValue(pDrAuthority, "x0253Update"))
        vpSec0253Reverse = IIf(GetDrValue(pDrAuthority, "x0253Reverse") = "", False, GetDrValue(pDrAuthority, "x0253Reverse"))
        vpSec0253Delete = IIf(GetDrValue(pDrAuthority, "x0253Delete") = "", False, GetDrValue(pDrAuthority, "x0253Delete"))
        vpSec0253ViewAll = IIf(GetDrValue(pDrAuthority, "x0253ViewAll") = "", False, GetDrValue(pDrAuthority, "x0253ViewAll"))

        ' 07 Z-SYSTEM
        ' ============
        vpSec0701 = IIf(GetDrValue(pDrAuthority, "x0701") = "", False, GetDrValue(pDrAuthority, "x0701"))

        vpSec0702 = IIf(GetDrValue(pDrAuthority, "x0702") = "", False, GetDrValue(pDrAuthority, "x0702"))
        vpSec0702Add = IIf(GetDrValue(pDrAuthority, "x0702Add") = "", False, GetDrValue(pDrAuthority, "x0702Add"))
        vpSec0702Edit = IIf(GetDrValue(pDrAuthority, "x0702Edit") = "", False, GetDrValue(pDrAuthority, "x0702Edit"))
        vpSec0702Delete = IIf(GetDrValue(pDrAuthority, "x0702Delete") = "", False, GetDrValue(pDrAuthority, "x0702Delete"))

        vpSec0702DocAdd = IIf(GetDrValue(pDrAuthority, "x0702DocAdd") = "", False, GetDrValue(pDrAuthority, "x0702DocAdd"))
        vpSec0702DocEdit = IIf(GetDrValue(pDrAuthority, "x0702DocEdit") = "", False, GetDrValue(pDrAuthority, "x0702DocEdit"))
        vpSec0702DocDelete = IIf(GetDrValue(pDrAuthority, "x0702DocDelete") = "", False, GetDrValue(pDrAuthority, "x0702DocDelete"))

        vpSec0703 = IIf(GetDrValue(pDrAuthority, "x0703") = "", False, GetDrValue(pDrAuthority, "x0703"))

        vpSec0704 = IIf(GetDrValue(pDrAuthority, "x0704") = "", False, GetDrValue(pDrAuthority, "x0704"))
        vpSec0704Add = IIf(GetDrValue(pDrAuthority, "x0704Add") = "", False, GetDrValue(pDrAuthority, "x0704Add"))
        vpSec0704Edit = IIf(GetDrValue(pDrAuthority, "x0704Edit") = "", False, GetDrValue(pDrAuthority, "x0704Edit"))
        vpSec0704EditFeature = IIf(GetDrValue(pDrAuthority, "x0704EditFeature") = "", False, GetDrValue(pDrAuthority, "x0704EditFeature")) '[jiancheng] 20130507 ST201305-029
        vpSec0704Delete = IIf(GetDrValue(pDrAuthority, "x0704Delete") = "", False, GetDrValue(pDrAuthority, "x0704Delete"))

        '[/CHRISTIAN] 20130423 ST201304-000127
        'vpSec0705 = IIf(GetDrValue(pDrAuthority, "x0705") = "", False, GetDrValue(pDrAuthority, "x0706")) 'Not To Be Used in System Group Authority 20130423 ST201304-000127
        vpSec0706 = IIf(GetDrValue(pDrAuthority, "x0706") = "", False, GetDrValue(pDrAuthority, "x0706"))
        'vpSec0707 = IIf(GetDrValue(pDrAuthority, "x0707") = "", False, GetDrValue(pDrAuthority, "x0707")) 'Not To Be Used in System Group Authority 20130423 ST201304-000127
        vpSec0708 = IIf(GetDrValue(pDrAuthority, "x0708") = "", False, GetDrValue(pDrAuthority, "x0708"))
        '[CHRISTIAN/] 20130423 ST201304-000127

        ' 08 Z-LAW
        ' =========
        vpSec0801 = IIf(GetDrValue(pDrAuthority, "x0801") = "", False, GetDrValue(pDrAuthority, "x0801"))

        vpSec0802 = IIf(GetDrValue(pDrAuthority, "x0802") = "", False, GetDrValue(pDrAuthority, "x0802"))
        vpSec0802Overall = IIf(GetDrValue(pDrAuthority, "x0802Overall") = "", False, GetDrValue(pDrAuthority, "x0802Overall"))
        vpSec0802Add = IIf(GetDrValue(pDrAuthority, "x0802Add") = "", False, GetDrValue(pDrAuthority, "x0802Add"))
        vpSec0802Edit = IIf(GetDrValue(pDrAuthority, "x0802Edit") = "", False, GetDrValue(pDrAuthority, "x0802Edit"))
        vpSec0802Delete = IIf(GetDrValue(pDrAuthority, "x0802Delete") = "", False, GetDrValue(pDrAuthority, "x0802Delete"))
        vpSec0802Status = IIf(GetDrValue(pDrAuthority, "x0802Status") = "", False, GetDrValue(pDrAuthority, "x0802Status"))

        vpSec0802Disb = IIf(GetDrValue(pDrAuthority, "x0802Disb") = "", False, GetDrValue(pDrAuthority, "x0802Disb"))
        vpSec0802DisbAdd = IIf(GetDrValue(pDrAuthority, "x0802DisbAdd") = "", False, GetDrValue(pDrAuthority, "x0802DisbAdd"))
        vpSec0802DisbEdit = IIf(GetDrValue(pDrAuthority, "x0802DisbEdit") = "", False, GetDrValue(pDrAuthority, "x0802DisbEdit"))
        vpSec0802DisbDelete = IIf(GetDrValue(pDrAuthority, "x0802DisbDelete") = "", False, GetDrValue(pDrAuthority, "x0802DisbDelete"))

        vpSec0802Event = IIf(GetDrValue(pDrAuthority, "x0802Event") = "", False, GetDrValue(pDrAuthority, "x0802Event"))
        vpSec0802EventAdd = IIf(GetDrValue(pDrAuthority, "x0802EventAdd") = "", False, GetDrValue(pDrAuthority, "x0802EventAdd"))
        vpSec0802EventEdit = IIf(GetDrValue(pDrAuthority, "x0802EventEdit") = "", False, GetDrValue(pDrAuthority, "x0802EventEdit"))
        vpSec0802EventDelete = IIf(GetDrValue(pDrAuthority, "x0802EventDelete") = "", False, GetDrValue(pDrAuthority, "x0802EventDelete"))
        vpSec0802EventStatus = IIf(GetDrValue(pDrAuthority, "x0802EventStatus") = "", False, GetDrValue(pDrAuthority, "x0802EventStatus"))

        vpSec0802Role = IIf(GetDrValue(pDrAuthority, "x0802Role") = "", False, GetDrValue(pDrAuthority, "x0802Role"))
        vpSec0802RoleAdd = IIf(GetDrValue(pDrAuthority, "x0802RoleAdd") = "", False, GetDrValue(pDrAuthority, "x0802RoleAdd"))
        vpSec0802RoleEdit = IIf(GetDrValue(pDrAuthority, "x0802RoleEdit") = "", False, GetDrValue(pDrAuthority, "x0802RoleEdit"))
        vpSec0802RoleDelete = IIf(GetDrValue(pDrAuthority, "x0802RoleDelete") = "", False, GetDrValue(pDrAuthority, "x0802RoleDelete"))

        vpSec0803 = IIf(GetDrValue(pDrAuthority, "x0803") = "", False, GetDrValue(pDrAuthority, "x0803"))
        vpSec0803Add = IIf(GetDrValue(pDrAuthority, "x0803Add") = "", False, GetDrValue(pDrAuthority, "x0803Add"))
        vpSec0803Edit = IIf(GetDrValue(pDrAuthority, "x0803Edit") = "", False, GetDrValue(pDrAuthority, "x0803Edit"))
        vpSec0803Delete = IIf(GetDrValue(pDrAuthority, "x0803Delete") = "", False, GetDrValue(pDrAuthority, "x0803Delete"))

        vpSec0804 = IIf(GetDrValue(pDrAuthority, "x0804") = "", False, GetDrValue(pDrAuthority, "x0804"))

        vpSec0805 = IIf(GetDrValue(pDrAuthority, "x0805") = "", False, GetDrValue(pDrAuthority, "x0805"))
        vpSec0805Add = IIf(GetDrValue(pDrAuthority, "x0805Add") = "", False, GetDrValue(pDrAuthority, "x0805Add"))
        vpSec0805Edit = IIf(GetDrValue(pDrAuthority, "x0805Edit") = "", False, GetDrValue(pDrAuthority, "x0805Edit"))
        vpSec0805Delete = IIf(GetDrValue(pDrAuthority, "x0805Delete") = "", False, GetDrValue(pDrAuthority, "x0805Delete"))

        vpSec0806 = IIf(GetDrValue(pDrAuthority, "x0806") = "", False, GetDrValue(pDrAuthority, "x0806"))
        vpSec0807 = IIf(GetDrValue(pDrAuthority, "x0807") = "", False, GetDrValue(pDrAuthority, "x0807"))
        vpSec0808 = IIf(GetDrValue(pDrAuthority, "x0808") = "", False, GetDrValue(pDrAuthority, "x0808"))
        vpSec0809 = IIf(GetDrValue(pDrAuthority, "x0809") = "", False, GetDrValue(pDrAuthority, "x0809"))

        ' 09 Z-ASSET
        ' ===========
        vpSec0901 = IIf(GetDrValue(pDrAuthority, "x0901") = "", False, GetDrValue(pDrAuthority, "x0901"))
        vpSec0902 = IIf(GetDrValue(pDrAuthority, "x0902") = "", False, GetDrValue(pDrAuthority, "x0902"))
        vpSec0903 = IIf(GetDrValue(pDrAuthority, "x0903") = "", False, GetDrValue(pDrAuthority, "x0903"))
        vpSec0904 = IIf(GetDrValue(pDrAuthority, "x0904") = "", False, GetDrValue(pDrAuthority, "x0904"))
        vpSec0905 = IIf(GetDrValue(pDrAuthority, "x0905") = "", False, GetDrValue(pDrAuthority, "x0905"))
        vpSec0906 = IIf(GetDrValue(pDrAuthority, "x0906") = "", False, GetDrValue(pDrAuthority, "x0906"))

        vpSec0902Add = IIf(GetDrValue(pDrAuthority, "x0902Add") = "", False, GetDrValue(pDrAuthority, "x0902Add"))
        vpSec0902Edit = IIf(GetDrValue(pDrAuthority, "x0902Edit") = "", False, GetDrValue(pDrAuthority, "x0902Edit"))
        vpSec0902Delete = IIf(GetDrValue(pDrAuthority, "x0902Delete") = "", False, GetDrValue(pDrAuthority, "x0902Delete"))
        vpSec0902ChSt = IIf(GetDrValue(pDrAuthority, "x0902ChSt") = "", False, GetDrValue(pDrAuthority, "x0902ChSt"))
        vpSec0902ChStO = IIf(GetDrValue(pDrAuthority, "x0902ChStO") = "", False, GetDrValue(pDrAuthority, "x0902ChStO"))
        vpSec0902ChStH = IIf(GetDrValue(pDrAuthority, "x0902ChStH") = "", False, GetDrValue(pDrAuthority, "x0902ChStH"))
        vpSec0902ChStR = IIf(GetDrValue(pDrAuthority, "x0902ChStR") = "", False, GetDrValue(pDrAuthority, "x0902ChStR"))
        vpSec0902ChStS = IIf(GetDrValue(pDrAuthority, "x0902ChStS") = "", False, GetDrValue(pDrAuthority, "x0902ChStS"))
        vpSec0902ChStX = IIf(GetDrValue(pDrAuthority, "x0902ChStX") = "", False, GetDrValue(pDrAuthority, "x0902ChStX"))
        vpSec0902ChStL = IIf(GetDrValue(pDrAuthority, "x0902ChStL") = "", False, GetDrValue(pDrAuthority, "x0902ChStL"))
        vpSec0902ChStF = IIf(GetDrValue(pDrAuthority, "x0902ChStF") = "", False, GetDrValue(pDrAuthority, "x0902ChStF"))
        vpSec0902ChStM = IIf(GetDrValue(pDrAuthority, "x0902ChStM") = "", False, GetDrValue(pDrAuthority, "x0902ChStM"))
        vpSec0902ChStV = IIf(GetDrValue(pDrAuthority, "x0902ChStV") = "", False, GetDrValue(pDrAuthority, "x0902ChStV"))
        vpSec0902ChStN = IIf(GetDrValue(pDrAuthority, "x0902ChStN") = "", False, GetDrValue(pDrAuthority, "x0902ChStN"))
        vpSec0902Print = IIf(GetDrValue(pDrAuthority, "x0902Print") = "", False, GetDrValue(pDrAuthority, "x0902Print"))
        vpSec0902Print1 = IIf(GetDrValue(pDrAuthority, "x0902Print1") = "", False, GetDrValue(pDrAuthority, "x0902Print1"))
        vpSec0902Print2 = IIf(GetDrValue(pDrAuthority, "x0902Print2") = "", False, GetDrValue(pDrAuthority, "x0902Print2"))
        vpSec0902Account = IIf(GetDrValue(pDrAuthority, "x0902Account") = "", False, GetDrValue(pDrAuthority, "x0902Account"))
        vpSec0902CostReturn = IIf(GetDrValue(pDrAuthority, "x0902CostReturn") = "", False, GetDrValue(pDrAuthority, "x0902CostReturn"))
        vpSec0902Purchase = IIf(GetDrValue(pDrAuthority, "x0902Purchase") = "", False, GetDrValue(pDrAuthority, "x0902Purchase"))
        vpSec0902Sold = IIf(GetDrValue(pDrAuthority, "x0902Sold") = "", False, GetDrValue(pDrAuthority, "x0902Sold"))
        vpSec0902Scrap = IIf(GetDrValue(pDrAuthority, "x0902Scrap") = "", False, GetDrValue(pDrAuthority, "x0902Scrap"))
        vpSec0902MarketCost = IIf(GetDrValue(pDrAuthority, "x0902MarketCost") = "", False, GetDrValue(pDrAuthority, "x0902MarketCost"))
        vpSec0902Others = IIf(GetDrValue(pDrAuthority, "x0902Others") = "", False, GetDrValue(pDrAuthority, "x0902Others"))
        vpSec0902PostToRental = IIf(GetDrValue(pDrAuthority, "x0902PostToRental") = "", False, GetDrValue(pDrAuthority, "x0902PostToRental"))
        vpSec0902FinanceInfo = IIf(GetDrValue(pDrAuthority, "x0902FinanceInfo") = "", False, GetDrValue(pDrAuthority, "x0902FinanceInfo"))
        vpSec0902ProfitAndLoss = IIf(GetDrValue(pDrAuthority, "x0902ProfitAndLoss") = "", False, GetDrValue(pDrAuthority, "x0902ProfitAndLoss"))

        vpSec0903Add = IIf(GetDrValue(pDrAuthority, "x0903Add") = "", False, GetDrValue(pDrAuthority, "x0903Add"))
        vpSec0903Edit = IIf(GetDrValue(pDrAuthority, "x0903Edit") = "", False, GetDrValue(pDrAuthority, "x0903Edit"))
        vpSec0903Delete = IIf(GetDrValue(pDrAuthority, "x0903Delete") = "", False, GetDrValue(pDrAuthority, "x0903Delete"))

        vpSec0904Add = IIf(GetDrValue(pDrAuthority, "x0904Add") = "", False, GetDrValue(pDrAuthority, "x0904Add"))
        vpSec0904Edit = IIf(GetDrValue(pDrAuthority, "x0904Edit") = "", False, GetDrValue(pDrAuthority, "x0904Edit"))
        vpSec0904Delete = IIf(GetDrValue(pDrAuthority, "x0904Delete") = "", False, GetDrValue(pDrAuthority, "x0904Delete"))

        vpSec0905P1 = IIf(GetDrValue(pDrAuthority, "x0905P1") = "", False, GetDrValue(pDrAuthority, "x0905P1"))
        vpSec0905P2 = IIf(GetDrValue(pDrAuthority, "x0905P2") = "", False, GetDrValue(pDrAuthority, "x0905P2"))
        vpSec0905P3 = IIf(GetDrValue(pDrAuthority, "x0905P3") = "", False, GetDrValue(pDrAuthority, "x0905P3"))
        vpSec0905P4 = IIf(GetDrValue(pDrAuthority, "x0905P4") = "", False, GetDrValue(pDrAuthority, "x0905P4"))

        vpSec0906Add = IIf(GetDrValue(pDrAuthority, "x0906Add") = "", False, GetDrValue(pDrAuthority, "x0906Add"))
        vpSec0906Edit = IIf(GetDrValue(pDrAuthority, "x0906Edit") = "", False, GetDrValue(pDrAuthority, "x0906Edit"))
        vpSec0906Delete = IIf(GetDrValue(pDrAuthority, "x0906Delete") = "", False, GetDrValue(pDrAuthority, "x0906Delete"))
        vpSec0906Approve = IIf(GetDrValue(pDrAuthority, "x0906Update") = "", False, GetDrValue(pDrAuthority, "x0906Update"))
        vpSec0906Complete = IIf(GetDrValue(pDrAuthority, "x0906Reverse") = "", False, GetDrValue(pDrAuthority, "x0906Reverse"))
        vpSec0906UnComplete = IIf(GetDrValue(pDrAuthority, "x0906UnComplete") = "", False, GetDrValue(pDrAuthority, "x0906UnComplete"))
        vpSec0906ChSt = IIf(GetDrValue(pDrAuthority, "x0906ChSt") = "", False, GetDrValue(pDrAuthority, "x0906ChSt"))
        vpSec0906Issue = IIf(GetDrValue(pDrAuthority, "x0906Issue") = "", False, GetDrValue(pDrAuthority, "x0906Issue"))

    End Sub
#End Region

#Region "Group Authority Module 10,11,12,13,14"
    Private Sub GroupAuthority_Retrieve3(ByVal pDrAuthority As SqlDataReader)
        ' 10 Z-FILTETRACK
        ' ================
        vpSec1001 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1001"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1001"))))

        vpSec1002 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1002"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1002"))))
        vpSec1002Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1002Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1002Add"))))
        vpSec1002Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1002Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1002Edit"))))
        vpSec1002Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1002Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1002Delete"))))
        vpSec1002Document = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1002Document"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1002Document"))))

        vpSec1003 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1003"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1003"))))
        vpSec1003Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1003Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1003Add"))))
        vpSec1003Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1003Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1003Edit"))))
        vpSec1003Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1003Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1003Delete"))))
        vpSec1003Status = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1003status"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1003status"))))
        vpSec1003ViewAll = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1003ViewAll"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1003ViewAll"))))

        vpSec1004 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1004"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1004"))))
        vpSec1004Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1004Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1004Add"))))
        vpSec1004Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1004Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1004Edit"))))
        vpSec1004Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1004Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1004Delete"))))
        vpSec1004Status = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1004status"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1004status"))))
        vpSec1004Document = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1004Document"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1004Document"))))
        vpSec1004Event = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1004Event"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1004Event"))))
        vpSec1004Status = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1004status"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1004status"))))

        vpSec1005 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1005"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1005"))))
        vpSec1006 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1006"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1006"))))

        vpSec1007 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1007"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1007"))))
        vpSec1007Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1007Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1007Add"))))
        vpSec1007Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1007Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1007Edit"))))

        vpSec1101 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1101"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1101"))))

        vpSec1102 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1102"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1102"))))
        vpSec1102Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1102Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1102Add"))))
        vpSec1102Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1102Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1102Edit"))))
        vpSec1102Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1102Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1102Delete"))))

        vpSec1103 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1103"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1103"))))
        vpSec1103Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1103Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1103Add"))))
        vpSec1103Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1103Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1103Edit"))))
        vpSec1103Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1103Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1103Delete"))))
        vpSec1103Change = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1103Change"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1103Change"))))
        vpSec1103Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1103Update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1103Update"))))
        vpSec1103Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1103Reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1103Reverse"))))

        vpSec1104 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1104"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1104"))))
        vpSec1104Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1104Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1104Add"))))
        vpSec1104Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1104Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1104Edit"))))
        vpSec1104Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1104Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1104Delete"))))
        vpSec1104Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1104Update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1104Update"))))
        vpSec1104Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1104Reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1104Reverse"))))

        vpSec1105 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1105"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1105"))))
        vpSec1105Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1105Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1105Add"))))
        vpSec1105Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1105Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1105Edit"))))
        vpSec1105Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1105Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1105Delete"))))
        vpSec1105Change = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1105Change"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1105Change"))))
        vpSec1105Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1105Update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1105Update"))))
        vpSec1105Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1105Reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1105Reverse"))))

        ' 12 Z-PROJECT
        ' =============
        vpSec1201 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1201"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1201"))))
        ' 1202-Catalog / Material
        vpSec1202 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1202"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1202"))))
        vpSec1202Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1202Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1202Add"))))
        vpSec1202Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1202Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1202Edit"))))
        vpSec1202Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1202Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1202Delete"))))
        ' 1203-Direct Cost
        vpSec1203 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1203"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1203"))))
        ' 1204-Material Group
        vpSec1204 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1204"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1204"))))
        vpSec1204Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1204Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1204Add"))))
        vpSec1204Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1204Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1204Edit"))))
        vpSec1204Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1204Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1204Delete"))))
        ' 1205-
        vpSec1205 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1205"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1205"))))
        ' 1206-Reports
        vpSec1206 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1206"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1206"))))
        ' 1207-Project Master
        vpSec1207 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207"))))
        vpSec1207Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207Add"))))
        vpSec1207Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207Edit"))))
        vpSec1207Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207Delete"))))
        vpSec1207Status = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207Status"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207Status"))))
        vpSec1207Material = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207Material"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207Material"))))
        vpSec1207Event = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207Event"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207Event"))))
        vpSec1207Role = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207Role"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207Role"))))
        vpSec1207Lock = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207Lock"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207Lock"))))
        vpSec1207AllProj = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207AllProj"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207AllProj"))))

        vpSec1207ProjUsers = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207ProjUsers"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207ProjUsers"))))
        vpSec1207ACCINFO = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207ACCINFO"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207ACCINFO"))))
        vpSec1207Transaction = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207Transaction"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207Transaction"))))
        vpSec1207CopyFrom = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207CopyFrom"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207CopyFrom"))))
        vpSec1207wip = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207wip"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207wip"))))
        vpSec1207COG = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207COG"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207COG"))))
        vpSec1207Billings = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207Billings"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207Billings"))))

        ' 1208-Roles
        vpSec1208 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1208"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1208"))))
        vpSec1208Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1208Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1208Add"))))
        vpSec1208Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1208Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1208Edit"))))
        vpSec1208Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1208Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1208Delete"))))
        ' 1209-Sub Contract
        vpSec1209 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209"))))
        vpSec1209_2 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209_2"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209_2"))))
        vpSec1209Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209Add"))))
        vpSec1209Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209Edit"))))
        vpSec1209Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209Delete"))))
        vpSec1209Status = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209Status"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209Status"))))
        vpSec1209Print = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209Print"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209Print"))))
        vpSec1209_2Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209_2Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209_2Add"))))
        vpSec1209_2Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209_2Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209_2Edit"))))
        vpSec1209_2Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209_2Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209_2Delete"))))
        vpSec1209_2Status = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209_2Status"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209_2Status"))))
        vpSec1209_2Print = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209_2Print"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209_2Print"))))
        vpSec1209_2Approve = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209_2Approve"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209_2Approve"))))
        ' 1210-Mass Recalculate
        vpSec1210 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1210"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1210"))))
        ' 1209-Sub Contract
        vpSec1209VOR = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209VOR"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209VOR"))))
        vpSec1209VO = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209VO"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209VO"))))
        vpSec1209Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209Update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209Update"))))
        vpSec1209Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209Reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209Reverse"))))
        vpSec1209_2Review = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209_2Review"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209_2Review"))))
        vpSec1207PRitem = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207PRitem"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1207PRitem"))))
        ' 1211-COSTDETAIL
        vpSec1211 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1211"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1211"))))
        vpSec1211ADD = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1211ADD"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1211ADD"))))
        vpSec1211EDIT = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1211EDIT"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1211EDIT"))))
        vpSec1211DELETE = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1211DELETE"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1211DELETE"))))
        vpSec1211BUDGETADJ = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1211BUDGETADJ"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1211BUDGETADJ"))))
        ' 1211-VO
        vpSec1212 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1212"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1212"))))
        vpSec1212Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1212Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1212Add"))))
        vpSec1212Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1212Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1212Edit"))))
        vpSec1212Status = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1212Status"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1212Status"))))
        vpSec1212Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1212Update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1212Update"))))
        vpSec1212Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1212Reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1212Reverse"))))
        vpSec1212Print = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1212Print"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1212Print"))))
        ' 1213-VOR
        vpSec1213 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1213"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1213"))))
        vpSec1213Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1213Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1213Add"))))
        vpSec1213Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1213Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1213Edit"))))
        vpSec1213Status = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1213Status"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1213Status"))))
        vpSec1213Print = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1213Print"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1213Print"))))
        ' 1211-BUDGET ADJUSTMENT
        vpSec1214 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1214"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1214"))))
        vpSec1214ADD = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1214ADD"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1214ADD"))))
        vpSec1214EDIT = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1214EDIT"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1214EDIT"))))
        vpSec1214SATUS = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1214SATUS"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1214SATUS"))))
        vpSec1214UPDATE = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1214UPDATE"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1214UPDATE"))))
        vpSec1214REVERSE = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1214REVERSE"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1214REVERSE"))))
        ' 1211-COSTDETAIL MATERIAL
        vpSec1215 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1215"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1215"))))
        vpSec1215ADD = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1215ADD"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1215ADD"))))
        vpSec1215EDIT = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1215EDIT"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1215EDIT"))))
        vpSec1215DELETE = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1215DELETE"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1215DELETE"))))
        vpSec1215BUDGETADJ = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1215BUDGETADJ"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1215BUDGETADJ"))))

        vpSec1214Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1214Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1214Delete"))))
        vpSec1212Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1212Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1212Delete"))))
        vpSec1209SubApprove = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209SubApprove"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209SubApprove"))))
        vpSec1213Review = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1213Review"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1213Review"))))
        vpSec1213GenVO = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1213GenVO"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1213GenVO"))))
        vpSec1213Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1213Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1213Delete"))))
        vpSec1209_2Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209_2Update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209_2Update"))))
        vpSec1209_2Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209_2Reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1209_2Reverse"))))
        ' 1216-PR ITEMS
        vpSec1216 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1216"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1216"))))
        vpSec1216Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1216Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1216Add"))))
        vpSec1216Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1216Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1216Edit"))))
        vpSec1216ChSt = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1216ChSt"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1216ChSt"))))
        vpSec1216Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1216Update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1216Update"))))
        vpSec1216Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1216Reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1216Reverse"))))
        vpSec1216ClosePR = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1216ClosePR"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1216ClosePR"))))
        vpSec1216Approve = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1216Approve"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1216Approve"))))

        vpSec1301 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1301"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1301"))))
        vpSec1301Ops = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1301Ops"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1301Ops"))))
        vpSec1301Interest = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1301Interest"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1301Interest"))))
        vpSec1301Sales = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1301Sales"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1301Sales"))))
        vpSec1301Payable = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1301Payable"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1301Payable"))))
        vpSec1301Stock = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1301Stock"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1301Stock"))))
        vpSec1301Monitor = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1301Monitor"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1301Monitor"))))

        ' 14 Z-STOCK
        ' ===========
        vpSec1401Overall = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401Overall"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401Overall"))))
        vpSec1401 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401"))))
        vpSec1401Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401Add"))))
        vpSec1401Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401Edit"))))
        vpSec1401Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401Delete"))))
        vpSec1401Plan = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401Plan"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401Plan"))))
        vpSec1401LocaTrans = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401LocaTrans"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401LocaTrans"))))
        vpSec1401LocaTransAdd = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401LocaTransAdd"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401LocaTransAdd"))))
        vpSec1401LocaTransEdit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401LocaTransEdit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401LocaTransEdit"))))
        vpSec1401LocaTransDel = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401LocaTransDel"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401LocaTransDel"))))
        vpSec1401LocaTransRecal = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401LocaTransRecal"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401LocaTransRecal"))))
        vpSec1401QtyAcc = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401QtyAcc"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401QtyAcc"))))
        vpSec1401Memo = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401Memo"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401Memo"))))
        vpSec1401StockIN = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401StockIN"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401StockIN"))))
        vpSec1401StockOUT = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401StockOUT"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401StockOUT"))))
        vpSec1401Transfer = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401Transfer"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401Transfer"))))
        vpSec1401StCh = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401StCh"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401StCh"))))
        vpSec1401Sync = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401Sync"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401Sync"))))
        vpSec1401PrintNorm = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401PrintNorm"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401PrintNorm"))))
        vpSec1401PrintValue = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401PrintValue"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401PrintValue"))))
        vpSec1401GRNCstVisible = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401GRNCstVisible"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401GRNCstVisible"))))
        vpSec1401SellingPrice = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401SellingPrice"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401SellingPrice"))))

        vpSec1402 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1402"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1402"))))
        vpSec1402Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1402Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1402Add"))))
        vpSec1402Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1402Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1402Edit"))))
        vpSec1402Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1402Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1402Delete"))))
        vpSec1402StCh = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1402StCh"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1402StCh"))))
        vpSec1402Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1402Update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1402Update"))))
        vpSec1402Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1402Reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1402Reverse"))))
        vpSec1402CurrVal = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1402CurrVal"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1402CurrVal"))))
        vpSec1402ViewCost = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1402ViewCost"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1402ViewCost"))))
        vpSec1402ViewAllDocuments = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1402ViewAllDocuments"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1402ViewAllDocuments"))))
        vpSec1402CostFactor = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1402CostFactor"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1402CostFactor"))))

        vpSec1403 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1403"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1403"))))
        vpSec1403Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1403Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1403Add"))))
        vpSec1403Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1403Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1403Edit"))))
        vpSec1403Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1403Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1403Delete"))))

        vpSec1404 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1404"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1404"))))
        vpSec1404Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1404Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1404Add"))))
        vpSec1404Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1404Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1404Edit"))))
        vpSec1404Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1404Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1404Delete"))))

        vpSec1405 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1405"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1405"))))
        vpSec1405Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1405Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1405Add"))))
        vpSec1405Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1405Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1405Edit"))))
        vpSec1405Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1405Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1405Delete"))))

        vpSec1412 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1412"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1412"))))
        vpSec1412Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1412Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1412Add"))))
        vpSec1412Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1412Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1412Edit"))))
        vpSec1412Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1412Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1412Delete"))))

        vpSec1414 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1414"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1414"))))

        vpSec1415 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1415"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1415"))))
        vpSec1415Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1415Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1415Add"))))
        vpSec1415Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1415Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1415Edit"))))
        vpSec1415Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1415Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1415Delete"))))
        vpSec1415StCh = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1415StCh"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1415StCh"))))
        vpSec1415Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1415Update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1415Update"))))
        vpSec1415Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1415Reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1415Reverse"))))

        vpSec1416 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1416"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1416"))))

        vpSec1417 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1417"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1417"))))
        vpSec1417Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1417Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1417Add"))))
        vpSec1417Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1417Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1417Edit"))))
        vpSec1417Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1417Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1417Delete"))))
        vpSec1417StCh = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1417StCh"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1417StCh"))))
        vpSec1417Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1417Update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1417Update"))))
        vpSec1417Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1417Reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1417Reverse"))))
        vpSec1417refresh = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1417refresh"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1417refresh"))))

        vpSec1421 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1421"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1421"))))
        vpSec1421Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1421Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1421Add"))))
        vpSec1421Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1421Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1421Edit"))))
        vpSec1421Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1421Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1421Delete"))))
        vpSec1421StCh = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1421StCh"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1421StCh"))))
        vpSec1421Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1421Update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1421Update"))))
        vpSec1421Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1421Reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1421Reverse"))))

        vpSec1422 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1422"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1422"))))

        vpSec1423 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1423"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1423"))))

        vpSec1424 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1424"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1424"))))
        vpSec1424Confirm = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1424Confirm"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1424Confirm"))))

        vpSec1425 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1425"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1425"))))
        vpSec1425Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1425Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1425Add"))))
        vpSec1425Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1425Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1425Edit"))))
        vpSec1425Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1425Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1425Delete"))))

        vpSec1426 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1426"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1426"))))
        vpSec1426Sms = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1426Sms"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1426Sms"))))
        vpSec1426AssignVeh = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1426AssignVeh"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1426AssignVeh"))))
        vpSec1426PrintInv = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1426PrintInv"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1426PrintInv"))))
        vpSec1426ReAssignVeh = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1426ReAssignVeh"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1426ReAssignVeh"))))
        vpSec1426ReArrangeVeh = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1426ReArrangeVeh"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1426ReArrangeVeh"))))
        vpSec1426Success = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1426Success"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1426Success"))))
        vpSec1426Failure = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1426Failure"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1426Failure"))))

        vpSec1427 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1427"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1427"))))
        vpSec1427PrintPickList = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1427PrintPickList"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1427PrintPickList"))))
        vpSec1427PrintInv = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1427PrintInv"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1427PrintInv"))))
        vpSec1427UnConfirm = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1427UnConfirm"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1427UnConfirm"))))
        vpSec1427PrintDelSummary = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1427PrintDelSummary"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1427PrintDelSummary"))))

        vpSec1428 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1428"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1428"))))

        vpSec1429 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1429"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1429"))))
        vpSec1429ScanAll = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1429ScanAll"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1429ScanAll"))))
        vpSec1430 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1430"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1430"))))
    End Sub

#End Region

#Region "Group Authority Module 15,16,17,18,19"
    Private Sub GroupAuthority_Retrieve4(ByVal pDrAuthority As SqlDataReader)
        ' 15 Z-FILE
        ' ==========
        vpSec1501 = IIf(GetDrValue(pDrAuthority, "x1501") = "", False, GetDrValue(pDrAuthority, "x1501"))
        vpSec1501Add = IIf(GetDrValue(pDrAuthority, "x1501Add") = "", False, GetDrValue(pDrAuthority, "x1501Add"))
        vpSec1501Edit = IIf(GetDrValue(pDrAuthority, "x1501Edit") = "", False, GetDrValue(pDrAuthority, "x1501Edit"))
        vpSec1501Delete = IIf(GetDrValue(pDrAuthority, "x1501Delete") = "", False, GetDrValue(pDrAuthority, "x1501Delete"))
        vpSec1501ChSt = IIf(GetDrValue(pDrAuthority, "x1501ChSt") = "", False, GetDrValue(pDrAuthority, "x1501ChSt"))
        vpSec1501Loan = IIf(GetDrValue(pDrAuthority, "x1501Loan") = "", False, GetDrValue(pDrAuthority, "x1501Loan"))
        vpSec1501Return = IIf(GetDrValue(pDrAuthority, "x1501Return") = "", False, GetDrValue(pDrAuthority, "x1501Return"))
        vpSec1501Extension = IIf(GetDrValue(pDrAuthority, "x1501Extension") = "", False, GetDrValue(pDrAuthority, "x1501Extension"))
        vpSec1502 = IIf(GetDrValue(pDrAuthority, "x1502") = "", False, GetDrValue(pDrAuthority, "x1502"))
        vpSec1502Transfer = IIf(GetDrValue(pDrAuthority, "x1502Transfer") = "", False, GetDrValue(pDrAuthority, "x1502Transfer"))
        vpSec1503 = IIf(GetDrValue(pDrAuthority, "x1503") = "", False, GetDrValue(pDrAuthority, "x1503"))
        vpSec1503Add = IIf(GetDrValue(pDrAuthority, "x1503Add") = "", False, GetDrValue(pDrAuthority, "x1503Add"))
        vpSec1503Edit = IIf(GetDrValue(pDrAuthority, "x1503Edit") = "", False, GetDrValue(pDrAuthority, "x1503Edit"))
        vpSec1503Delete = IIf(GetDrValue(pDrAuthority, "x1503Delete") = "", False, GetDrValue(pDrAuthority, "x1503Delete"))
        vpSec1503ChSt = IIf(GetDrValue(pDrAuthority, "x1503ChSt") = "", False, GetDrValue(pDrAuthority, "x1503ChSt"))
        vpSec1515 = IIf(GetDrValue(pDrAuthority, "x1515") = "", False, GetDrValue(pDrAuthority, "x1515"))

        ' 17 Z-HR
        ' ========
        vpSec1703 = IIf(GetDrValue(pDrAuthority, "x1703") = "", False, GetDrValue(pDrAuthority, "x1703"))
        vpSec1703Add = IIf(GetDrValue(pDrAuthority, "x1703Add") = "", False, GetDrValue(pDrAuthority, "x1703Add"))
        vpSec1703Edit = IIf(GetDrValue(pDrAuthority, "x1703Edit") = "", False, GetDrValue(pDrAuthority, "x1703Edit"))
        vpSec1703Delete = IIf(GetDrValue(pDrAuthority, "x1703Delete") = "", False, GetDrValue(pDrAuthority, "x1703Delete"))
        vpSec1703ChSt = IIf(GetDrValue(pDrAuthority, "x1703ChSt") = "", False, GetDrValue(pDrAuthority, "x1703ChSt"))
        vpSec1703Payroll = IIf(GetDrValue(pDrAuthority, "x1703Payroll") = "", False, GetDrValue(pDrAuthority, "x1703Payroll"))
        vpSec1703PayrollEdit = IIf(GetDrValue(pDrAuthority, "x1703PayrollEdit") = "", False, GetDrValue(pDrAuthority, "x1703PayrollEdit"))
        vpSec1703Leave = IIf(GetDrValue(pDrAuthority, "x1703Leave") = "", False, GetDrValue(pDrAuthority, "x1703Leave"))
        vpSec1703LeaveEn = IIf(GetDrValue(pDrAuthority, "x1703LeaveEn") = "", False, GetDrValue(pDrAuthority, "x1703LeaveEn"))
        vpSec1703Overall = IIf(GetDrValue(pDrAuthority, "x1703Overall") = "", False, GetDrValue(pDrAuthority, "x1703Overall"))
        vpSec1703LeaveAn = IIf(GetDrValue(pDrAuthority, "x1703LeaveAn") = "", False, GetDrValue(pDrAuthority, "x1703LeaveAn"))
        vpSec1703LeavePc = IIf(GetDrValue(pDrAuthority, "x1703LeavePc") = "", False, GetDrValue(pDrAuthority, "x1703LeavePc"))


        vpSec1701 = IIf(GetDrValue(pDrAuthority, "x1701") = "", False, GetDrValue(pDrAuthority, "x1701"))
        vpSec1701Add = IIf(GetDrValue(pDrAuthority, "x1701Add") = "", False, GetDrValue(pDrAuthority, "x1701Add"))
        vpSec1701Edit = IIf(GetDrValue(pDrAuthority, "x1701Edit") = "", False, GetDrValue(pDrAuthority, "x1701Edit"))
        vpSec1701Delete = IIf(GetDrValue(pDrAuthority, "x1701Delete") = "", False, GetDrValue(pDrAuthority, "x1701Delete"))
        vpSec1701ChSt = IIf(GetDrValue(pDrAuthority, "x1701ChSt") = "", False, GetDrValue(pDrAuthority, "x1701ChSt"))
        vpSec1701Approve = IIf(GetDrValue(pDrAuthority, "x1701Approve") = "", False, GetDrValue(pDrAuthority, "x1701Approve"))
        vpSec1701BasicDet = IIf(GetDrValue(pDrAuthority, "x1701BasicDet") = "", False, GetDrValue(pDrAuthority, "x1701BasicDet"))
        vpSec1701BasicDetAdd = IIf(GetDrValue(pDrAuthority, "x1701BasicDetAdd") = "", False, GetDrValue(pDrAuthority, "x1701BasicDetAdd"))
        vpSec1701BasicDetEdit = IIf(GetDrValue(pDrAuthority, "x1701BasicDetEdit") = "", False, GetDrValue(pDrAuthority, "x1701BasicDetEdit"))
        vpSec1701BasicDetDelete = IIf(GetDrValue(pDrAuthority, "x1701BasicDetDelete") = "", False, GetDrValue(pDrAuthority, "x1701BasicDetDelete"))
        vpSec1709 = IIf(GetDrValue(pDrAuthority, "x1709") = "", False, GetDrValue(pDrAuthority, "x1709"))
        vpSec1709Add = IIf(GetDrValue(pDrAuthority, "x1709Add") = "", False, GetDrValue(pDrAuthority, "x1709Add"))
        vpSec1709Edit = IIf(GetDrValue(pDrAuthority, "x1709Edit") = "", False, GetDrValue(pDrAuthority, "x1709Edit"))
        vpSec1709Delete = IIf(GetDrValue(pDrAuthority, "x1709Delete") = "", False, GetDrValue(pDrAuthority, "x1709Delete"))
        vpSec1710 = IIf(GetDrValue(pDrAuthority, "x1710") = "", False, GetDrValue(pDrAuthority, "x1710"))
        vpSec1710Add = IIf(GetDrValue(pDrAuthority, "x1710Add") = "", False, GetDrValue(pDrAuthority, "x1710Add"))
        vpSec1710Edit = IIf(GetDrValue(pDrAuthority, "x1710Edit") = "", False, GetDrValue(pDrAuthority, "x1710Edit"))
        vpSec1710Delete = IIf(GetDrValue(pDrAuthority, "x1710Delete") = "", False, GetDrValue(pDrAuthority, "x1710Delete"))
        vpSec1708 = IIf(GetDrValue(pDrAuthority, "x1708") = "", False, GetDrValue(pDrAuthority, "x1708"))
        vpSec1715 = IIf(GetDrValue(pDrAuthority, "x1715") = "", False, GetDrValue(pDrAuthority, "x1715"))
        vpSec1715Add = IIf(GetDrValue(pDrAuthority, "x1715Add") = "", False, GetDrValue(pDrAuthority, "x1715Add"))
        vpSec1715Edit = IIf(GetDrValue(pDrAuthority, "x1715Edit") = "", False, GetDrValue(pDrAuthority, "x1715Edit"))
        vpSec1715Delete = IIf(GetDrValue(pDrAuthority, "x1715Delete") = "", False, GetDrValue(pDrAuthority, "x1715Delete"))
        vpSec1715ChSt = IIf(GetDrValue(pDrAuthority, "x1715ChSt") = "", False, GetDrValue(pDrAuthority, "x1715ChSt"))
        vpSec1715Approve = IIf(GetDrValue(pDrAuthority, "x1715Approve") = "", False, GetDrValue(pDrAuthority, "x1715Approve"))
        vpSec1716 = IIf(GetDrValue(pDrAuthority, "x1716") = "", False, GetDrValue(pDrAuthority, "x1716"))
        vpSec1716Add = IIf(GetDrValue(pDrAuthority, "x1716Add") = "", False, GetDrValue(pDrAuthority, "x1716Add"))
        vpSec1716Edit = IIf(GetDrValue(pDrAuthority, "x1716Edit") = "", False, GetDrValue(pDrAuthority, "x1716Edit"))
        vpSec1716Delete = IIf(GetDrValue(pDrAuthority, "x1716Delete") = "", False, GetDrValue(pDrAuthority, "x1716Delete"))
        vpSec1717Access = IIf(GetDrValue(pDrAuthority, "x1717Access") = "", False, GetDrValue(pDrAuthority, "x1717Access"))
        vpSec1717Add = IIf(GetDrValue(pDrAuthority, "x1717ADD") = "", False, GetDrValue(pDrAuthority, "x1717ADD"))
        vpSec1717Edit = IIf(GetDrValue(pDrAuthority, "x1717edit") = "", False, GetDrValue(pDrAuthority, "x1717edit"))
        vpSec1717Delete = IIf(GetDrValue(pDrAuthority, "x1717delete") = "", False, GetDrValue(pDrAuthority, "x1717delete"))

        ' 18 Z-POS
        ' =========
        vpSec1801 = IIf(GetDrValue(pDrAuthority, "x1801") = "", False, GetDrValue(pDrAuthority, "x1801"))
        vpSec1802 = IIf(GetDrValue(pDrAuthority, "x1802") = "", False, GetDrValue(pDrAuthority, "x1802"))
        vpSec1802Sale = IIf(GetDrValue(pDrAuthority, "x1802Sale") = "", False, GetDrValue(pDrAuthority, "x1802Sale"))
        vpSec1802Edit = IIf(GetDrValue(pDrAuthority, "x1802Edit") = "", False, GetDrValue(pDrAuthority, "x1802Edit"))
        vpSec1802Credit = IIf(GetDrValue(pDrAuthority, "x1802Credit") = "", False, GetDrValue(pDrAuthority, "x1802Credit"))
        vpSec1802Settle = IIf(GetDrValue(pDrAuthority, "x1802Settle") = "", False, GetDrValue(pDrAuthority, "x1802Settle"))
        vpSec1802Delete = IIf(GetDrValue(pDrAuthority, "x1802Delete") = "", False, GetDrValue(pDrAuthority, "x1802Delete"))
        vpSec1802NewSales = IIf(GetDrValue(pDrAuthority, "x1802NewSales") = "", False, GetDrValue(pDrAuthority, "x1802NewSales"))
        vpSec1802Drawer = IIf(GetDrValue(pDrAuthority, "x1802Drawer") = "", False, GetDrValue(pDrAuthority, "x1802Drawer"))
        vpSec1802Others = IIf(GetDrValue(pDrAuthority, "x1802Others") = "", False, GetDrValue(pDrAuthority, "x1802Others"))
        vpSec1802FOC = IIf(GetDrValue(pDrAuthority, "x1802FOC") = "", False, GetDrValue(pDrAuthority, "x1802FOC"))
        vpSec1802Discount = IIf(GetDrValue(pDrAuthority, "x1802Discount") = "", False, GetDrValue(pDrAuthority, "x1802Discount"))
        vpSec1802Coupon = IIf(GetDrValue(pDrAuthority, "x1802Coupon") = "", False, GetDrValue(pDrAuthority, "x1802Coupon"))
        vpSec1802Return = IIf(GetDrValue(pDrAuthority, "x1802Return") = "", False, GetDrValue(pDrAuthority, "x1802Return"))
        vpSec1802GiftCert = IIf(GetDrValue(pDrAuthority, "x1802GiftCert") = "", False, GetDrValue(pDrAuthority, "x1802GiftCert"))
        vpSec1802Bottle = IIf(GetDrValue(pDrAuthority, "x1802Bottle") = "", False, GetDrValue(pDrAuthority, "x1802Bottle"))
        vpSec1802TradeIn = IIf(GetDrValue(pDrAuthority, "x1802TradeIn") = "", False, GetDrValue(pDrAuthority, "x1802TradeIn"))
        vpSec1802StockIn = IIf(GetDrValue(pDrAuthority, "x1802StockIn") = "", False, GetDrValue(pDrAuthority, "x1802StockIn"))
        vpSec1802MergeTransfer = IIf(GetDrValue(pDrAuthority, "x1802MergeTransfer") = "", False, GetDrValue(pDrAuthority, "x1802MergeTransfer"))
        vpSec1802SplitBill = IIf(GetDrValue(pDrAuthority, "x1802SplitBill") = "", False, GetDrValue(pDrAuthority, "x1802SplitBill"))
        vpSec1802PayIn = IIf(GetDrValue(pDrAuthority, "x1802PayIn") = "", False, GetDrValue(pDrAuthority, "x1802PayIn"))
        vpSec1802PayOUT = IIf(GetDrValue(pDrAuthority, "x1802PayOUT") = "", False, GetDrValue(pDrAuthority, "x1802PayOUT"))
        vpSec1802NonSales = IIf(GetDrValue(pDrAuthority, "x1802NonSales") = "", False, GetDrValue(pDrAuthority, "x1802NonSales"))
        vpSec1802DrawerEnquiry = IIf(GetDrValue(pDrAuthority, "x1802DrawerEnquiry") = "", False, GetDrValue(pDrAuthority, "x1802DrawerEnquiry"))
        vpSec1802UI = IIf(GetDrValue(pDrAuthority, "x1802UI") = "", False, GetDrValue(pDrAuthority, "x1802UI"))
        vpSec1802Void = IIf(GetDrValue(pDrAuthority, "x1802Void") = "", False, GetDrValue(pDrAuthority, "x1802Void"))
        vpSec1802Hold = IIf(GetDrValue(pDrAuthority, "x1802Hold") = "", False, GetDrValue(pDrAuthority, "x1802Hold"))
        vpSec1802Recall = IIf(GetDrValue(pDrAuthority, "x1802Recall") = "", False, GetDrValue(pDrAuthority, "x1802Recall"))
        vpSec1802SalesEnquiry = IIf(GetDrValue(pDrAuthority, "x1802SalesEnquiry") = "", False, GetDrValue(pDrAuthority, "x1802SalesEnquiry"))
        vpSec1802Receipt = IIf(GetDrValue(pDrAuthority, "x1802Receipt") = "", False, GetDrValue(pDrAuthority, "x1802Receipt"))
        vpSec1802Report = IIf(GetDrValue(pDrAuthority, "x1802Report") = "", False, GetDrValue(pDrAuthority, "x1802Report"))
        vpSec1802ReportA = IIf(GetDrValue(pDrAuthority, "x1802ReportA") = "", False, GetDrValue(pDrAuthority, "x1802ReportA"))
        vpSec1802ReportB = IIf(GetDrValue(pDrAuthority, "x1802ReportB") = "", False, GetDrValue(pDrAuthority, "x1802ReportB"))
        vpSec1802ReportC = IIf(GetDrValue(pDrAuthority, "x1802ReportC") = "", False, GetDrValue(pDrAuthority, "x1802ReportC"))
        vpSec1802ReportD = IIf(GetDrValue(pDrAuthority, "x1802ReportD") = "", False, GetDrValue(pDrAuthority, "x1802ReportD"))
        vpSec1802ChSt = IIf(GetDrValue(pDrAuthority, "x1802ChSt") = "", False, GetDrValue(pDrAuthority, "x1802ChSt"))
        vpSec1802ManualItem = IIf(GetDrValue(pDrAuthority, "x1802ManualItem") = "", False, GetDrValue(pDrAuthority, "x1802ManualItem"))
        vpSec1802RefundQty = IIf(GetDrValue(pDrAuthority, "x1802RefundQty") = "", False, GetDrValue(pDrAuthority, "x1802RefundQty"))
        vpSec1802MinPrice = IIf(GetDrValue(pDrAuthority, "x1802MinPrice") = "", False, GetDrValue(pDrAuthority, "x1802MinPrice"))
        vpSec1803 = IIf(GetDrValue(pDrAuthority, "x1803") = "", False, GetDrValue(pDrAuthority, "x1803"))
        vpSec1803Add = IIf(GetDrValue(pDrAuthority, "x1803Add") = "", False, GetDrValue(pDrAuthority, "x1803Add"))
        vpSec1803Edit = IIf(GetDrValue(pDrAuthority, "x1803Edit") = "", False, GetDrValue(pDrAuthority, "x1803Edit"))
        vpSec1803Delete = IIf(GetDrValue(pDrAuthority, "x1803Delete") = "", False, GetDrValue(pDrAuthority, "x1803Delete"))
        vpSec1804 = IIf(GetDrValue(pDrAuthority, "x1804") = "", False, GetDrValue(pDrAuthority, "x1804"))
        vpSec1804Add = IIf(GetDrValue(pDrAuthority, "x1804Add") = "", False, GetDrValue(pDrAuthority, "x1804Add"))
        vpSec1804Edit = IIf(GetDrValue(pDrAuthority, "x1804Edit") = "", False, GetDrValue(pDrAuthority, "x1804Edit"))
        vpSec1804Delete = IIf(GetDrValue(pDrAuthority, "x1804Delete") = "", False, GetDrValue(pDrAuthority, "x1804Delete"))
        vpSec1805 = IIf(GetDrValue(pDrAuthority, "x1805") = "", False, GetDrValue(pDrAuthority, "x1805"))
        vpSec1806 = IIf(GetDrValue(pDrAuthority, "x1806") = "", False, GetDrValue(pDrAuthority, "x1806"))
        vpSec1808 = IIf(GetDrValue(pDrAuthority, "x1808") = "", False, GetDrValue(pDrAuthority, "x1808"))
        vpSec1809 = IIf(GetDrValue(pDrAuthority, "x1809") = "", False, GetDrValue(pDrAuthority, "x1809"))
        vpSec1811 = IIf(GetDrValue(pDrAuthority, "x1811") = "", False, GetDrValue(pDrAuthority, "x1811"))
        vpSec1812 = IIf(GetDrValue(pDrAuthority, "x1812") = "", False, GetDrValue(pDrAuthority, "x1812"))
        vpSec1812Add = IIf(GetDrValue(pDrAuthority, "x1812Add") = "", False, GetDrValue(pDrAuthority, "x1812Add"))
        vpSec1812Edit = IIf(GetDrValue(pDrAuthority, "x1812Edit") = "", False, GetDrValue(pDrAuthority, "x1812Edit"))
        vpSec1812Delete = IIf(GetDrValue(pDrAuthority, "x1812Delete") = "", False, GetDrValue(pDrAuthority, "x1812Delete"))
        vpSec1813 = IIf(GetDrValue(pDrAuthority, "x1813") = "", False, GetDrValue(pDrAuthority, "x1813"))
        vpSec1813Add = IIf(GetDrValue(pDrAuthority, "x1813Add") = "", False, GetDrValue(pDrAuthority, "x1813Add"))
        vpSec1813Edit = IIf(GetDrValue(pDrAuthority, "x1813Edit") = "", False, GetDrValue(pDrAuthority, "x1813Edit"))
        vpSec1813Delete = IIf(GetDrValue(pDrAuthority, "x1813Delete") = "", False, GetDrValue(pDrAuthority, "x1813Delete"))
        vpSec1814 = IIf(GetDrValue(pDrAuthority, "x1814") = "", False, GetDrValue(pDrAuthority, "x1814"))
        vpSec1814Add = IIf(GetDrValue(pDrAuthority, "x1814Add") = "", False, GetDrValue(pDrAuthority, "x1814Add"))
        vpSec1814Edit = IIf(GetDrValue(pDrAuthority, "x1814Edit") = "", False, GetDrValue(pDrAuthority, "x1814Edit"))
        vpSec1814Delete = IIf(GetDrValue(pDrAuthority, "x1814Delete") = "", False, GetDrValue(pDrAuthority, "x1814Delete"))
        vpSec1815 = IIf(GetDrValue(pDrAuthority, "x1815") = "", False, GetDrValue(pDrAuthority, "x1815"))
        vpSec1815Add = IIf(GetDrValue(pDrAuthority, "x1815Add") = "", False, GetDrValue(pDrAuthority, "x1815Add"))
        vpSec1815Edit = IIf(GetDrValue(pDrAuthority, "x1815Edit") = "", False, GetDrValue(pDrAuthority, "x1815Edit"))
        vpSec1815Delete = IIf(GetDrValue(pDrAuthority, "x1815Delete") = "", False, GetDrValue(pDrAuthority, "x1815Delete"))
        vpSec1816 = IIf(GetDrValue(pDrAuthority, "x1816") = "", False, GetDrValue(pDrAuthority, "x1816"))
        vpSec1816Add = IIf(GetDrValue(pDrAuthority, "x1816Add") = "", False, GetDrValue(pDrAuthority, "x1816Add"))
        vpSec1816Edit = IIf(GetDrValue(pDrAuthority, "x1816Edit") = "", False, GetDrValue(pDrAuthority, "x1816Edit"))
        vpSec1816Delete = IIf(GetDrValue(pDrAuthority, "x1816Delete") = "", False, GetDrValue(pDrAuthority, "x1816Delete"))
        vpSec1818 = IIf(GetDrValue(pDrAuthority, "x1818") = "", False, GetDrValue(pDrAuthority, "x1818"))
        vpSec1820 = IIf(GetDrValue(pDrAuthority, "x1820") = "", False, GetDrValue(pDrAuthority, "x1820"))
        vpSec1820Add = IIf(GetDrValue(pDrAuthority, "x1820Add") = "", False, GetDrValue(pDrAuthority, "x1820Add"))
        vpSec1820Edit = IIf(GetDrValue(pDrAuthority, "x1820Edit") = "", False, GetDrValue(pDrAuthority, "x1820Edit"))
        vpSec1820Delete = IIf(GetDrValue(pDrAuthority, "x1820Delete") = "", False, GetDrValue(pDrAuthority, "x1820Delete"))
        vpSec1821 = IIf(GetDrValue(pDrAuthority, "x1821") = "", False, GetDrValue(pDrAuthority, "x1821"))

        ' 19 Z-WORKSHOP
        ' ==============
        vpSec1901 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1901"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1901"))))
        vpSec1901Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1901Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1901Add"))))
        vpSec1901Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1901Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1901Edit"))))
        vpSec1901Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1901Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1901Delete"))))
        vpSec1901Billing = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1901Billing"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1901Billing"))))
        vpSec1901OutProcess = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1901OutProcess"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1901OutProcess"))))

        vpSec1904 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1904"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1904"))))
        vpSec1904Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1904Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1904Add"))))
        vpSec1904Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1904Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1904Edit"))))
        vpSec1904Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1904Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1904Delete"))))

        vpSec1905 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1905"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1905"))))
        vpSec1905Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1905Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1905Add"))))
        vpSec1905Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1905Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1905Edit"))))
        vpSec1905Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1905Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1905Delete"))))

        vpSec1908 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1908"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1908"))))
        vpSec1908Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1908Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1908Add"))))
        vpSec1908Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1908Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1908Edit"))))
        vpSec1908Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1908Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1908Delete"))))

        vpSec1909 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1909"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1909"))))
        vpSec1909Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1909Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1909Add"))))
        vpSec1909Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1909Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1909Edit"))))
        vpSec1909Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1909Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1909Delete"))))

        vpSec1910 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1910"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1910"))))
        vpSec1910Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1910Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1910Add"))))
        vpSec1910Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1910Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1910Edit"))))
        vpSec1910Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1910Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1910Delete"))))

        vpSec1911 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1911"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1911"))))
        vpSec1911Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1911Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1911Add"))))
        vpSec1911Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1911Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1911Edit"))))
        vpSec1911Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1911Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1911Delete"))))
    End Sub
#End Region

#Region "Group Authority Module 20,21,22,23"
    Private Sub GroupAuthority_Retrieve5(ByVal pDrAuthority As SqlDataReader)
        ' 21 Z-RENTAL/Z-HIRE
        ' ===================
        vpsec2101 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2101"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2101"))))
        vpSec2101Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2101Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2101Add"))))
        vpSec2101Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2101Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2101Edit"))))
        vpSec2101Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2101Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2101Delete"))))
        vpSec2101Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2101Update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2101Update"))))
        vpSec2101Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2101Reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2101Reverse"))))
        vpSec2101ChSt = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2101ChSt"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2101ChSt"))))
        vpSec2101ViewAll = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2101ViewAll"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2101ViewAll"))))
        vpSec2101Editslsmn = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2101Editslsmn"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2101Editslsmn"))))
        vpsec2101Editincharge = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2101Editincharge"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2101Editincharge"))))

        vpSec2105 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2105"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2105"))))
        vpSec2105Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2105Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2105Add"))))
        vpSec2105Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2105Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2105Edit"))))
        vpSec2105Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2105Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2105Delete"))))
        vpSec2105Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2105Update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2105Update"))))
        vpSec2105Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2105Reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2105Reverse"))))
        vpSec2105ChSt = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2105ChSt"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2105ChSt"))))

        vpSec2106 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2106"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2106"))))
        vpSec2106Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2106Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2106Add"))))
        vpSec2106Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2106Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2106Edit"))))
        vpSec2106Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2106Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2106Delete"))))
        vpSec2106Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2106Update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2106Update"))))
        vpSec2106Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2106Reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2106Reverse"))))
        vpSec2106ChSt = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2106ChSt"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2106ChSt"))))

        vpSec2107 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2107"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2107"))))
        vpSec2107Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2107Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2107Add"))))
        vpSec2107Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2107Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2107Edit"))))
        vpSec2107Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2107Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2107Delete"))))
        vpSec2107Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2107Update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2107Update"))))
        vpSec2107Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2107Reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2107Reverse"))))
        vpSec2107ChSt = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2107ChSt"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2107ChSt"))))

        vpSec2108 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2108"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2108"))))
        vpSec2108Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2108Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2108Add"))))
        vpSec2108Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2108Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2108Edit"))))
        vpSec2108Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2108Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2108Delete"))))
        vpSec2108ChSt = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2108ChSt"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2108ChSt"))))

        vpSec2109 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2109"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2109"))))
        vpSec2109Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2109Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2109Add"))))
        vpSec2109Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2109Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2109Edit"))))
        vpSec2109Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2109Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2109Delete"))))
        vpSec2109ChSt = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2109ChSt"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2109ChSt"))))
        vpSec2109Print = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2109Print"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2109Print"))))
        vpSec2109Import = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2109Import"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2109Import"))))
        vpSec2109PrintBill = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2109PrintBill"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2109PrintBill"))))
        vpSec2109GenerateBill = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2109GenerateBill"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2109GenerateBill"))))

        vpSec2110 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2110"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2110"))))
        vpSec2110Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2110Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2110Add"))))
        vpSec2110Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2110Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2110Edit"))))

        vpSec2111 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111"))))
        vpSec2111Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111Add"))))
        vpSec2111Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111Edit"))))
        vpSec2111Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111Delete"))))
        vpSec2111ChSt = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111ChSt"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111ChSt"))))
        vpSec2111CostType = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111CostType"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111CostType"))))
        vpSec2111ItemStatusHistory = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111ItemStatusHistory"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111ItemStatusHistory"))))
        vpSec2111Certification = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111Certification"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111Certification"))))
        vpSec2111OpSt = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111OpSt"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111OpSt"))))
        vpSec2111MovementHistory = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111MovementHistory"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111MovementHistory"))))

        vpSec2112 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2112"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2112"))))
        vpSec2112Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2112Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2112Add"))))
        vpSec2112Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2112Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2112Edit"))))
        vpSec2112Print = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2112Print"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2112Print"))))
        vpSec2112ChSt = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2112ChSt"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2112ChSt"))))
        vpSec2112CheckInStatus = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2112CheckInStatus"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2112CheckInStatus"))))

        vpSec2113 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2113"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2113"))))
        vpSec2113Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2113Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2113Add"))))
        vpSec2113Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2113Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2113Edit"))))
        vpSec2113ChSt = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2113ChSt"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2113ChSt"))))
        vpSec2113Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2113Update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2113Update"))))
        vpSec2113Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2113Reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2113Reverse"))))
        vpSec2113Renew = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2113Renew"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2113Renew"))))

        vpSec2114 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2114"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2114"))))
        vpSec2114Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2114Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2114Add"))))
        vpSec2114Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2114Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2114Edit"))))
        vpSec2114Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2114Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2114Delete"))))

        vpSec2115 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2115"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2115"))))
        vpSec2115Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2115Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2115Add"))))
        vpSec2115Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2115Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2115Edit"))))
        vpSec2115Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2115Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2115Delete"))))
        vpSec2115Print = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2115Print"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2115Print"))))

        vpSec2116 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2116"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2116"))))

        vpSec2117 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2117"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2117"))))

        vpSec2118 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2118"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2118"))))
        vpSec2118Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2118Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2118Add"))))
        vpSec2118Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2118Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2118Edit"))))
        vpSec2118Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2118Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2118Delete"))))

        vpSec2119 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2119"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2119"))))
        vpSec2119Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2119Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2119Add"))))
        vpSec2119Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2119Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2119Edit"))))
        vpSec2119Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2119Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2119Delete"))))
        vpSec2119ChSt = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2119ChSt"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2119ChSt"))))

        vpSec2120 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2120"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2120"))))

        ' 22 Z-PAYROLL
        ' =============
        vpSec2201Overall = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201Overall"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201Overall"))))
        vpSec2201 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201"))))
        vpSec2201Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201Add"))))
        vpSec2201Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201Edit"))))
        vpSec2201Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201Delete"))))
        vpSec2201Payroll = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201Payroll"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201Payroll"))))
        vpSec2201PayrollEdit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201PayrollEdit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201PayrollEdit"))))
        vpSec2201PayrollLock = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201PayrollLock"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201PayrollLock"))))
        vpSec2201PayrollUnLock = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201PayrollUnLock"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201PayrollUnLock"))))
        vpSec2201TimeSheetLock = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201TimeSheetLock"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201TimeSheetLock"))))
        vpSec2201TimeSheetUnLock = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201TimeSheetUnLock"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201TimeSheetUnLock"))))
        vpSec2201TimeSheetRecLock = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201TimeSheetRecLock"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201TimeSheetRecLock"))))
        vpSec2201TimeSheetRecUnLock = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201TimeSheetRecUnLock"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201TimeSheetRecUnLock"))))

        vpSec2202 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2202"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2202"))))
        vpSec2202Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2202Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2202Add"))))
        vpSec2202Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2202Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2202Edit"))))
        vpSec2202Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2202Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2202Delete"))))

        vpSec2203 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2203"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2203"))))
        vpSec2203Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2203Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2203Add"))))
        vpSec2203Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2203Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2203Edit"))))
        vpSec2203Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2203Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2203Delete"))))

        vpSec2204 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2204"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2204"))))
        vpSec2204Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2204Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2204Add"))))
        vpSec2204Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2204Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2204Edit"))))
        vpSec2204Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2204Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2204Delete"))))

        vpSec2205 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2205"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2205"))))
        vpSec2205Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2205Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2205Add"))))
        vpSec2205Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2205Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2205Edit"))))
        vpSec2205Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2205Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2205Delete"))))

        vpSec2206 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2206"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2206"))))
        vpSec2206Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2206Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2206Add"))))
        vpSec2206Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2206Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2206Edit"))))
        vpSec2206Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2206Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2206Delete"))))


        vpSec2207 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2207"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2207"))))
        vpSec2207Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2207Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2207Add"))))
        vpSec2207Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2207Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2207Edit"))))
        vpSec2207Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2207Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2207Delete"))))

        vpSec2209 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2209"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2209"))))
        vpSec2209Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2209Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2209Add"))))
        vpSec2209Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2209Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2209Edit"))))
        vpSec2209Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2209Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2209Delete"))))

        vpSec2211 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2211"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2211"))))
        vpSec2211Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2211Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2211Add"))))
        vpSec2211Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2211Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2211Edit"))))
        vpSec2211Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2211Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2211Delete"))))

        vpSec2212 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2212"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2212"))))
        vpSec2213 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2213"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2213"))))
        vpSec2213Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2213Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2213Edit"))))
        vpSec2215 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2215"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2215"))))

        vpSec2216 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2216"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2216"))))
        vpSec2216Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2216Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2216Add"))))
        vpSec2216Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2216Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2216Edit"))))
        vpSec2216Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2216Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2216Delete"))))


        vpSec2217 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2217"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2217"))))



    End Sub
#End Region

#Region "Group Authority Module 24,25,26,27,28,29,30"
    Private Sub GroupAuthority_Retrieve6(ByVal pDrAuthority As SqlDataReader)
        ' 24 Z-SERVICE
        ' =============
        vpSec2401 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2401"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2401"))))

        ' 2412 - Operation Reports
        vpSec2411 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2411"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2411"))))
        vpSec2411Set1 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2411Set1"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2411Set1"))))
        vpSec2411JobOrder = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2411JobOrder"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2411JobOrder"))))
        vpSec2411Asset = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2411Asset"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2411Asset"))))
        vpSec2411Contract = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2411Contract"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2411Contract"))))
        vpSec2411Set2 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2411Set2"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2411Set2"))))

        ' 2412 - Service Contract
        vpSec2412 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412"))))
        vpSec2412Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412Add"))))
        vpSec2412Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412Edit"))))
        vpSec2412Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412Delete"))))
        vpSec2412Print = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412Print"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412Print"))))
        vpSec2412ChSt = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412ChSt"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412ChSt"))))
        vpSec2412Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412Update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412Update"))))
        vpSec2412Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412Reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412Reverse"))))
        vpSec2412Process = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412Process"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412Process"))))
        vpSec2412Early = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412Early"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412Early"))))
        vpSec2412Term = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412Term"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412Term"))))
        vpSec2412Cancel = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412Cancel"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412Cancel"))))
        vpSec2412Renewal = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412Renewal"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412Renewal"))))
        vpSec2412ServiceEButton = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412ServiceEButton"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412ServiceEButton"))))
        ' 2413 - Service Record
        vpSec2413 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2413"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2413"))))
        vpSec2413Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2413Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2413Add"))))
        vpSec2413Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2413Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2413Edit"))))
        vpSec2413Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2413Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2413Delete"))))
        vpSec2413Print = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2413Print"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2413Print"))))
        vpSec2413ChSt = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2413ChSt"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2413ChSt"))))
        vpSec2413Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2413Update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2413Update"))))
        vpSec2413Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2413Reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2413Reverse"))))
        vpSec2413ViewAll = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2413ViewAll"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2413ViewAll"))))

        ' 2414 - Job Order
        vpSec2414 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2414"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2414"))))
        vpSec2414Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2414Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2414Add"))))
        vpSec2414Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2414Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2414Edit"))))
        vpSec2414Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2414Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2414Delete"))))
        vpSec2414Print = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2414Print"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2414Print"))))
        vpSec2414Button = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2414Button"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2414Button"))))
        vpSec2414ViewAll = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2414ViewAll"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2414ViewAll"))))

        ' 2415 - Client Assets
        vpSec2415 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2415"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2415"))))
        vpSec2415Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2415Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2415Add"))))
        vpSec2415Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2415Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2415Edit"))))
        vpSec2415Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2415Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2415Delete"))))
        vpSec2415Print = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2415Print"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2415Print"))))
        vpSec2415ChSt = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2415ChSt"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2415ChSt"))))

        ' 2416 - Incident Module
        vpSec2416 = IIf(GetDrValue(pDrAuthority, "x2416") = "", False, GetDrValue(pDrAuthority, "x2416"))
        vpSec2416Add = IIf(GetDrValue(pDrAuthority, "x2416Add") = "", False, GetDrValue(pDrAuthority, "x2416Add"))
        vpSec2416Edit = IIf(GetDrValue(pDrAuthority, "x2416Edit") = "", False, GetDrValue(pDrAuthority, "x2416Edit"))
        vpSec2416Delete = IIf(GetDrValue(pDrAuthority, "x2416Delete") = "", False, GetDrValue(pDrAuthority, "x2416Delete"))
        vpSec2416Print = IIf(GetDrValue(pDrAuthority, "x2416Print") = "", False, GetDrValue(pDrAuthority, "x2416Print"))
        vpSec2416ChSt = IIf(GetDrValue(pDrAuthority, "x2416ChSt") = "", False, GetDrValue(pDrAuthority, "x2416ChSt"))
        vpSec2416ToQuote = IIf(GetDrValue(pDrAuthority, "x2416ToQuote") = "", False, GetDrValue(pDrAuthority, "x2416ToQuote"))
        vpSec2416JobOrder = IIf(GetDrValue(pDrAuthority, "x2416JobOrder") = "", False, GetDrValue(pDrAuthority, "x2416JobOrder"))
        vpSec2416KIV = IIf(GetDrValue(pDrAuthority, "x2416KIV") = "", False, GetDrValue(pDrAuthority, "x2416KIV"))
        vpSec2416Noted = IIf(GetDrValue(pDrAuthority, "x2416Noted") = "", False, GetDrValue(pDrAuthority, "x2416Noted"))
        vpSec2416Attended = IIf(GetDrValue(pDrAuthority, "x2416Attended") = "", False, GetDrValue(pDrAuthority, "x2416Attended"))
        vpSec2416Voided = IIf(GetDrValue(pDrAuthority, "x2416Voided") = "", False, GetDrValue(pDrAuthority, "x2416Voided"))
        vpSec2416Improvement = IIf(GetDrValue(pDrAuthority, "x2416Improvement") = "", False, GetDrValue(pDrAuthority, "x2416Improvement"))
        vpSec2416SMS = IIf(GetDrValue(pDrAuthority, "x2416SMS") = "", False, GetDrValue(pDrAuthority, "x2416SMS"))
        vpSec2416ActionBy = IIf(GetDrValue(pDrAuthority, "x2416ActionBy") = "", False, GetDrValue(pDrAuthority, "x2416ActionBy"))
        vpSec2416EditActionNotes = IIf(GetDrValue(pDrAuthority, "x2416EditActionNotes") = "", False, GetDrValue(pDrAuthority, "x2416EditActionNotes"))
        vpSec2416ViewAll = IIf(GetDrValue(pDrAuthority, "x2416ViewAll") = "", False, GetDrValue(pDrAuthority, "x2416ViewAll"))

        ' 2417 -FAULT/PROBLEM
        vpSec2417 = IIf(GetDrValue(pDrAuthority, "x2417") = "", False, GetDrValue(pDrAuthority, "x2417"))
        vpSec2417ADD = IIf(GetDrValue(pDrAuthority, "x2417ADD") = "", False, GetDrValue(pDrAuthority, "x2417ADD"))
        vpSec2417EDIT = IIf(GetDrValue(pDrAuthority, "x2417EDIT") = "", False, GetDrValue(pDrAuthority, "x2417EDIT"))
        vpSec2417PRINT = IIf(GetDrValue(pDrAuthority, "x2417PRINT") = "", False, GetDrValue(pDrAuthority, "x2417PRINT"))
        vpSec2417CHST = IIf(GetDrValue(pDrAuthority, "x2417CHST") = "", False, GetDrValue(pDrAuthority, "x2417CHST"))


        ' 26 Z-CLINIC
        ' ============
        vpSec2601 = IIf(GetDrValue(pDrAuthority, "x2601") = "", False, GetDrValue(pDrAuthority, "x2601"))
        vpSec2602 = IIf(GetDrValue(pDrAuthority, "x2602") = "", False, GetDrValue(pDrAuthority, "x2602"))

        vpSec2603 = IIf(GetDrValue(pDrAuthority, "x2603") = "", False, GetDrValue(pDrAuthority, "x2603"))
        vpSec2603Add = IIf(GetDrValue(pDrAuthority, "x2603Add") = "", False, GetDrValue(pDrAuthority, "x2603Add"))
        vpSec2603Edit = IIf(GetDrValue(pDrAuthority, "x2603Edit") = "", False, GetDrValue(pDrAuthority, "x2603Edit"))
        vpSec2603Delete = IIf(GetDrValue(pDrAuthority, "x2603Delete") = "", False, GetDrValue(pDrAuthority, "x2603Delete"))

        vpSec2604 = IIf(GetDrValue(pDrAuthority, "x2604") = "", False, GetDrValue(pDrAuthority, "x2604"))
        vpSec2604Add = IIf(GetDrValue(pDrAuthority, "x2604Add") = "", False, GetDrValue(pDrAuthority, "x2604Add"))
        vpSec2604Edit = IIf(GetDrValue(pDrAuthority, "x2604Edit") = "", False, GetDrValue(pDrAuthority, "x2604Edit"))
        vpSec2604Delete = IIf(GetDrValue(pDrAuthority, "x2604Delete") = "", False, GetDrValue(pDrAuthority, "x2604Delete"))
        vpsec2604Status = IIf(GetDrValue(pDrAuthority, "x2604Status") = "", False, GetDrValue(pDrAuthority, "x2604Status"))

        vpSec2605 = IIf(GetDrValue(pDrAuthority, "x2605") = "", False, GetDrValue(pDrAuthority, "x2605"))
        vpSec2605Add = IIf(GetDrValue(pDrAuthority, "x2605Add") = "", False, GetDrValue(pDrAuthority, "x2605Add"))
        vpSec2605Edit = IIf(GetDrValue(pDrAuthority, "x2605Edit") = "", False, GetDrValue(pDrAuthority, "x2605Edit"))
        vpSec2605Delete = IIf(GetDrValue(pDrAuthority, "x2605Delete") = "", False, GetDrValue(pDrAuthority, "x2605Delete"))

        vpSec2606 = IIf(GetDrValue(pDrAuthority, "x2606") = "", False, GetDrValue(pDrAuthority, "x2606"))

        vpSec2607 = IIf(GetDrValue(pDrAuthority, "x2607") = "", False, GetDrValue(pDrAuthority, "x2607"))
        vpSec2607Add = IIf(GetDrValue(pDrAuthority, "x2607Add") = "", False, GetDrValue(pDrAuthority, "x2607Add"))
        vpSec2607Edit = IIf(GetDrValue(pDrAuthority, "x2607Edit") = "", False, GetDrValue(pDrAuthority, "x2607Edit"))
        vpSec2607Delete = IIf(GetDrValue(pDrAuthority, "x2607Delete") = "", False, GetDrValue(pDrAuthority, "x2607Delete"))

        vpSec2608 = IIf(GetDrValue(pDrAuthority, "x2608") = "", False, GetDrValue(pDrAuthority, "x2608"))
        vpSec2608Clinic = IIf(GetDrValue(pDrAuthority, "x2608Clinic") = "", False, GetDrValue(pDrAuthority, "x2608Clinic"))
        vpSec2608Donor = IIf(GetDrValue(pDrAuthority, "x2608Donor") = "", False, GetDrValue(pDrAuthority, "x2608Donor"))
        vpSec2608Member = IIf(GetDrValue(pDrAuthority, "x2608Member") = "", False, GetDrValue(pDrAuthority, "x2608Member"))

        vpSec2610 = IIf(GetDrValue(pDrAuthority, "x2610") = "", False, GetDrValue(pDrAuthority, "x2610"))
        vpSec2610Add = IIf(GetDrValue(pDrAuthority, "x2610Add") = "", False, GetDrValue(pDrAuthority, "x2610Add"))
        vpSec2610Edit = IIf(GetDrValue(pDrAuthority, "x2610Edit") = "", False, GetDrValue(pDrAuthority, "x2610Edit"))
        vpSec2610Delete = IIf(GetDrValue(pDrAuthority, "x2610Delete") = "", False, GetDrValue(pDrAuthority, "x2610Delete"))

        vpSec2611 = IIf(GetDrValue(pDrAuthority, "x2611") = "", False, GetDrValue(pDrAuthority, "x2611"))
        vpSec2611Add = IIf(GetDrValue(pDrAuthority, "x2611Add") = "", False, GetDrValue(pDrAuthority, "x2611Add"))
        vpSec2611Edit = IIf(GetDrValue(pDrAuthority, "x2611Edit") = "", False, GetDrValue(pDrAuthority, "x2611Edit"))
        vpSec2611Delete = IIf(GetDrValue(pDrAuthority, "x2611Delete") = "", False, GetDrValue(pDrAuthority, "x2611Delete"))

        vpSec2612ViewAll = IIf(GetDrValue(pDrAuthority, "x2612ViewAll") = "", False, GetDrValue(pDrAuthority, "x2612ViewAll"))

        vpSec2613 = IIf(GetDrValue(pDrAuthority, "x2613") = "", False, GetDrValue(pDrAuthority, "x2613"))
        vpSec2613add = IIf(GetDrValue(pDrAuthority, "x2613Add") = "", False, GetDrValue(pDrAuthority, "x2613Add"))
        vpSec2613edit = IIf(GetDrValue(pDrAuthority, "x2613edit") = "", False, GetDrValue(pDrAuthority, "x2613edit"))
        vpSec2613delete = IIf(GetDrValue(pDrAuthority, "x2613delete") = "", False, GetDrValue(pDrAuthority, "x2613delete"))
        vpSec2613status = IIf(GetDrValue(pDrAuthority, "x2613status") = "", False, GetDrValue(pDrAuthority, "x2613status"))
        vpSec2613update = IIf(GetDrValue(pDrAuthority, "x2613update") = "", False, GetDrValue(pDrAuthority, "x2613update"))
        vpSec2613Reverse = IIf(GetDrValue(pDrAuthority, "x2613Reverse") = "", False, GetDrValue(pDrAuthority, "x2613Reverse"))

        ' 27 Z-TAILOR
        ' ============

        ' 28 Z- 
        ' ==============

        ' 29 Z-LOGISTIC
        ' ==============

        ' 30 Z-PROPERTY
        ' ==============
    End Sub
#End Region


#Region "Group Authority Module 24,25,26,27,28,29,30 New Table"
    Private Sub GroupAuthority_Retrieve7ZW(ByVal pDrAuthority As SqlDataReader)
        ' 05 Z-WHEELS
        ' =============
        vpSec0501 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0501"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0501"))))
        ' 0502 -HP
        vpSec0502 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0502"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0502"))))
        vpSec0502Insert = IIf(GetDrValue(pDrAuthority, "x0502Insert") = "", False, GetDrValue(pDrAuthority, "x0502Insert"))
        vpSec0502Add = IIf(GetDrValue(pDrAuthority, "x0502Add") = "", False, GetDrValue(pDrAuthority, "x0502Add"))
        vpSec0502Edit = IIf(GetDrValue(pDrAuthority, "x0502Edit") = "", False, GetDrValue(pDrAuthority, "x0502Edit"))
        vpSec0502Delete = IIf(GetDrValue(pDrAuthority, "x0502Delete") = "", False, GetDrValue(pDrAuthority, "x0502Delete"))
        vpSec0502Print = IIf(GetDrValue(pDrAuthority, "x0502Print") = "", False, GetDrValue(pDrAuthority, "x0502Print"))
        vpSec0502ChSt = IIf(GetDrValue(pDrAuthority, "x0502ChSt") = "", False, GetDrValue(pDrAuthority, "x0502ChSt"))
        vpSec0502Lock = IIf(GetDrValue(pDrAuthority, "x0502Lock") = "", False, GetDrValue(pDrAuthority, "x0502Lock"))
        vpSec0502AddInst = IIf(GetDrValue(pDrAuthority, "x0502AddInst") = "", False, GetDrValue(pDrAuthority, "x0502AddInst"))
        vpSec0502AddSett = IIf(GetDrValue(pDrAuthority, "x0502AddSett") = "", False, GetDrValue(pDrAuthority, "x0502AddSett"))
        vpSec0502TransEdit = IIf(GetDrValue(pDrAuthority, "x0502TransEdit") = "", False, GetDrValue(pDrAuthority, "x0502TransEdit"))
        vpSec0502TransVoid = IIf(GetDrValue(pDrAuthority, "x0502TransVoid") = "", False, GetDrValue(pDrAuthority, "x0502TransVoid"))
        vpSec0502TransUpdate = IIf(GetDrValue(pDrAuthority, "x0502TransUpdate") = "", False, GetDrValue(pDrAuthority, "x0502TransUpdate"))
        vpSec0502TransPrint = IIf(GetDrValue(pDrAuthority, "x0502TransPrint") = "", False, GetDrValue(pDrAuthority, "x0502TransPrint"))
        vpSec0502TransReturnCheque = IIf(GetDrValue(pDrAuthority, "x0502TransReturnCheque") = "", False, GetDrValue(pDrAuthority, "x0502TransReturnCheque"))
        vpSec0502TransReverse = IIf(GetDrValue(pDrAuthority, "x0502TransReverse") = "", False, GetDrValue(pDrAuthority, "x0502TransReverse"))
        vpSec0502TransLateDue = IIf(GetDrValue(pDrAuthority, "x0502TransLateDue") = "", False, GetDrValue(pDrAuthority, "x0502TransLateDue"))
        vpSec0502TransCalc = IIf(GetDrValue(pDrAuthority, "x0502TransCalc") = "", False, GetDrValue(pDrAuthority, "x0502TransCalc"))
        vpSec0502AddEvent = IIf(GetDrValue(pDrAuthority, "x0502AddEvent") = "", False, GetDrValue(pDrAuthority, "x0502AddEvent"))
        vpSec0502EditEvent = IIf(GetDrValue(pDrAuthority, "x0502EditEvent") = "", False, GetDrValue(pDrAuthority, "x0502EditEvent"))
        vpSec0502DeleteEvent = IIf(GetDrValue(pDrAuthority, "x0502DeleteEvent") = "", False, GetDrValue(pDrAuthority, "x0502DeleteEvent"))
        vpSec0502Report = IIf(GetDrValue(pDrAuthority, "x0502Report") = "", False, GetDrValue(pDrAuthority, "x0502Report"))
        vpSec0502PayType = IIf(GetDrValue(pDrAuthority, "x0502PayType") = "", False, GetDrValue(pDrAuthority, "x0502PayType"))
        vpSec0502PromiseDate = IIf(GetDrValue(pDrAuthority, "x0502PromiseDate") = "", False, GetDrValue(pDrAuthority, "x0502PromiseDate"))
        vpSec0502LockCollection = IIf(GetDrValue(pDrAuthority, "x0502LockCollection") = "", False, GetDrValue(pDrAuthority, "x0502LockCollection"))

        vpSec0502ReceiptDateChange = IIf(GetDrValue(pDrAuthority, "x0502ReceiptDateChange") = "", False, GetDrValue(pDrAuthority, "x0502ReceiptDateChange"))
        vpSec0502InstLateChargeIncurred = IIf(GetDrValue(pDrAuthority, "x0502InstLateChargeIncurred") = "", False, GetDrValue(pDrAuthority, "x0502InstLateChargeIncurred"))
        vpSec0502SettRebateLoad = IIf(GetDrValue(pDrAuthority, "x0502SettRebateLoad") = "", False, GetDrValue(pDrAuthority, "x0502SettRebateLoad"))
        vpSec0502SettRebateLoadPct = IIf(GetDrValue(pDrAuthority, "x0502SettRebateLoadPct") = "", False, GetDrValue(pDrAuthority, "x0502SettRebateLoadPct"))
        vpSec0502SettRebate = IIf(GetDrValue(pDrAuthority, "x0502SettRebate") = "", False, GetDrValue(pDrAuthority, "x0502SettRebate"))
        vpSec0502SettLateChargesPct = IIf(GetDrValue(pDrAuthority, "x0502SettLateChargesPct") = "", False, GetDrValue(pDrAuthority, "x0502SettLateChargesPct"))
        vpSec0502SettLateChargesIncurred = IIf(GetDrValue(pDrAuthority, "x0502SettLateChargesIncurred") = "", False, GetDrValue(pDrAuthority, "x0502SettLateChargesIncurred"))

        vpSec0502InstAddnLateSvcCharges = IIf(GetDrValue(pDrAuthority, "x0502InstAddnLateSvcCharges") = "", False, GetDrValue(pDrAuthority, "x0502InstAddnLateSvcCharges"))
        vpSec0502InstLateChargesRcv = IIf(GetDrValue(pDrAuthority, "x0502InstLateChargesRcv") = "", False, GetDrValue(pDrAuthority, "x0502InstLateChargesRcv"))
        vpSec0502SettAddnLateSvcCharges = IIf(GetDrValue(pDrAuthority, "x0502SettAddnLateSvcCharges") = "", False, GetDrValue(pDrAuthority, "x0502SettAddnLateSvcCharges"))
        vpSec0502ViewLteChrgsDet = IIf(GetDrValue(pDrAuthority, "x0502ViewLteChrgsDet") = "", False, GetDrValue(pDrAuthority, "x0502ViewLteChrgsDet"))

        vpSec0502ERemark = IIf(GetDrValue(pDrAuthority, "x0502ERemark") = "", False, GetDrValue(pDrAuthority, "x0502ERemark"))
        vpSec0502ENotes = IIf(GetDrValue(pDrAuthority, "x0502ENotes") = "", False, GetDrValue(pDrAuthority, "x0502ENotes"))

        vpSec0502CheckOS = IIf(GetDrValue(pDrAuthority, "x0502CheckOS") = "", False, GetDrValue(pDrAuthority, "x0502CheckOS"))
        vpSec0502CheckOSInst = IIf(GetDrValue(pDrAuthority, "x0502CheckOSInst") = "", False, GetDrValue(pDrAuthority, "x0502CheckOSInst"))
        vpSec0502CheckOSSett = IIf(GetDrValue(pDrAuthority, "x0502CheckOSSett") = "", False, GetDrValue(pDrAuthority, "x0502CheckOSSett"))
        vpSec0502F7Print = IIf(GetDrValue(pDrAuthority, "x0502F7Print") = "", False, GetDrValue(pDrAuthority, "x0502F7Print"))
        vpSec0502NormalLedger = IIf(GetDrValue(pDrAuthority, "x0502NormalLedger") = "", False, GetDrValue(pDrAuthority, "x0502NormalLedger"))
        vpSec0502StockCard = IIf(GetDrValue(pDrAuthority, "x0502StockCard") = "", False, GetDrValue(pDrAuthority, "x0502StockCard"))
        vpSec0502CouponStyle = IIf(GetDrValue(pDrAuthority, "x0502CouponStyle") = "", False, GetDrValue(pDrAuthority, "x0502CouponStyle"))
        vpSec0502HPLedger = IIf(GetDrValue(pDrAuthority, "x0502HPLedger") = "", False, GetDrValue(pDrAuthority, "x0502HPLedger"))
        vpSec0502HPLedgerFormat2 = IIf(GetDrValue(pDrAuthority, "x0502HPLedgerFormat2") = "", False, GetDrValue(pDrAuthority, "x0502HPLedgerFormat2"))
        vpSec0502AgmtProfile = IIf(GetDrValue(pDrAuthority, "x0502AgmtProfile") = "", False, GetDrValue(pDrAuthority, "x0502AgmtProfile"))

        vpSec0502HPLedgerCustomer = IIf(GetDrValue(pDrAuthority, "x0502HPLedgerCustomer") = "", False, GetDrValue(pDrAuthority, "x0502HPLedgerCustomer"))
        vpSec0502HPLedgerInternal = IIf(GetDrValue(pDrAuthority, "x0502HPLedgerInternal") = "", False, GetDrValue(pDrAuthority, "x0502HPLedgerInternal"))
        vpSec0502NormalLedgerCustomer = IIf(GetDrValue(pDrAuthority, "x0502NormalLedgerCustomer") = "", False, GetDrValue(pDrAuthority, "x0502NormalLedgerCustomer"))
        vpSec0502NormalLedgerInternal = IIf(GetDrValue(pDrAuthority, "x0502NormalLedgerInternal") = "", False, GetDrValue(pDrAuthority, "x0502NormalLedgerInternal"))
        vpSec0502HPRelatedForms = IIf(GetDrValue(pDrAuthority, "x0502HPRelatedForms") = "", False, GetDrValue(pDrAuthority, "x0502HPRelatedForms"))
        vpSec0502StopRepoSMS = IIf(GetDrValue(pDrAuthority, "x0502StopRepoSMS") = "", False, GetDrValue(pDrAuthority, "x0502StopRepoSMS"))

        vpSec0502EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x0502EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x0502EDocumentAccess"))
        vpSec0502EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x0502EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x0502EDocumentAdd"))
        vpSec0502EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x0502EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x0502EDocumentEdit"))
        vpSec0502EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x0502EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x0502EDocumentDelete"))
        vpSec0502ReturnCheque = IIf(GetDrValue(pDrAuthority, "x0502ReturnCheque") = "", False, GetDrValue(pDrAuthority, "x0502ReturnCheque"))
        ' 0503 -VT
        vpSec0503 = IIf(GetDrValue(pDrAuthority, "x0503") = "", False, GetDrValue(pDrAuthority, "x0503"))

        vpSec0503PA = IIf(GetDrValue(pDrAuthority, "x0503PA") = "", False, GetDrValue(pDrAuthority, "x0503PA"))
        vpSec0503PAAdd = IIf(GetDrValue(pDrAuthority, "x0503PAAdd") = "", False, GetDrValue(pDrAuthority, "x0503PAAdd"))
        vpSec0503PAEdit = IIf(GetDrValue(pDrAuthority, "x0503PAEdit") = "", False, GetDrValue(pDrAuthority, "x0503PAEdit"))
        vpSec0503PAInsert = IIf(GetDrValue(pDrAuthority, "x0503PAInsert") = "", False, GetDrValue(pDrAuthority, "x0503PAInsert"))
        vpSec0503PAPrint = IIf(GetDrValue(pDrAuthority, "x0503PAPrint") = "", False, GetDrValue(pDrAuthority, "x0503PAPrint"))
        vpSec0503PAPrintF7 = IIf(GetDrValue(pDrAuthority, "x0503PAPrintF7") = "", False, GetDrValue(pDrAuthority, "x0503PAPrintF7"))
        vpSec0503PAChSt = IIf(GetDrValue(pDrAuthority, "x0503PAChSt") = "", False, GetDrValue(pDrAuthority, "x0503PAChSt"))
        vpSec0503PAUpdate = IIf(GetDrValue(pDrAuthority, "x0503PAUpdate") = "", False, GetDrValue(pDrAuthority, "x0503PAUpdate"))
        vpSec0503PAReverse = IIf(GetDrValue(pDrAuthority, "x0503PAReverse") = "", False, GetDrValue(pDrAuthority, "x0503PAReverse"))
        vpSec0503PAPostAcc = IIf(GetDrValue(pDrAuthority, "x0503PAPostAcc") = "", False, GetDrValue(pDrAuthority, "x0503PAPostAcc"))
        vpSec0503PAUnpostAcc = IIf(GetDrValue(pDrAuthority, "x0503PAUnpostAcc") = "", False, GetDrValue(pDrAuthority, "x0503PAUnpostAcc"))
        vpSec0503PATotalDue = IIf(GetDrValue(pDrAuthority, "x0503PATotalDue") = "", False, GetDrValue(pDrAuthority, "x0503PATotalDue"))
        vpSec0503PASettled = IIf(GetDrValue(pDrAuthority, "x0503PASettled") = "", False, GetDrValue(pDrAuthority, "x0503PASettled"))
        vpSec0503PADetails = IIf(GetDrValue(pDrAuthority, "x0503PADetails") = "", False, GetDrValue(pDrAuthority, "x0503PADetails"))
        vpSec0503PARecalculate = IIf(GetDrValue(pDrAuthority, "x0503PARecalculate") = "", False, GetDrValue(pDrAuthority, "x0503PARecalculate"))
        vpSec0503PAViewAll = IIf(GetDrValue(pDrAuthority, "x0503PAViewAll") = "", False, GetDrValue(pDrAuthority, "x0503PAViewAll"))
        vpSec0503PAEDocumentAccess = IIf(GetDrValue(pDrAuthority, "x0503PAEDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x0503PAEDocumentAccess"))
        vpSec0503PAEDocumentAdd = IIf(GetDrValue(pDrAuthority, "x0503PAEDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x0503PAEDocumentAdd"))
        vpSec0503PAEDocumentEdit = IIf(GetDrValue(pDrAuthority, "x0503PAEDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x0503PAEDocumentEdit"))
        vpSec0503PAEDocumentDelete = IIf(GetDrValue(pDrAuthority, "x0503PAEDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x0503PAEDocumentDelete"))
        vpSec0503PAViewAllContact = IIf(GetDrValue(pDrAuthority, "x0503PAViewAllContact") = "", False, GetDrValue(pDrAuthority, "x0503PAViewAllContact"))

        vpSec0503OVM = IIf(GetDrValue(pDrAuthority, "x0503OVM") = "", False, GetDrValue(pDrAuthority, "x0503OVM"))
        vpSec0503OVMF4Vehicle = IIf(GetDrValue(pDrAuthority, "x0503OVMF4Vehicle") = "", False, GetDrValue(pDrAuthority, "x0503OVMF4Vehicle"))
        vpSec0503OVMSalesInternalNotes = IIf(GetDrValue(pDrAuthority, "x0503OVMSalesInternalNotes") = "", False, GetDrValue(pDrAuthority, "x0503OVMSalesInternalNotes"))
        vpSec0503StockMaster = IIf(GetDrValue(pDrAuthority, "x0503StockMaster") = "", False, GetDrValue(pDrAuthority, "x0503StockMaster"))
        vpSec0503OVMDetails = IIf(GetDrValue(pDrAuthority, "x0503OVMDetails") = "", False, GetDrValue(pDrAuthority, "x0503OVMDetails"))
        vpSec0503OVMProfitLoss = IIf(GetDrValue(pDrAuthority, "x0503OVMProfitLoss") = "", False, GetDrValue(pDrAuthority, "x0503OVMProfitLoss"))
        vpSec0503OVVehicleNo = IIf(GetDrValue(pDrAuthority, "x0503OVVehicleNo") = "", False, GetDrValue(pDrAuthority, "x0503OVVehicleNo"))
        vpSec0503OVEngineNo = IIf(GetDrValue(pDrAuthority, "x0503OVEngineNo") = "", False, GetDrValue(pDrAuthority, "x0503OVEngineNo"))
        vpSec0503OVChassisNo = IIf(GetDrValue(pDrAuthority, "x0503OVChassisNo") = "", False, GetDrValue(pDrAuthority, "x0503OVChassisNo"))
        vpSec0503OVVehicleInfo = IIf(GetDrValue(pDrAuthority, "x0503OVVehicleInfo") = "", False, GetDrValue(pDrAuthority, "x0503OVVehicleInfo"))
        vpSec0503New = IIf(GetDrValue(pDrAuthority, "x0503New") = "", False, GetDrValue(pDrAuthority, "x0503New"))
        vpSec0503Used = IIf(GetDrValue(pDrAuthority, "x0503Used") = "", False, GetDrValue(pDrAuthority, "x0503Used"))

        vpSec0503IVD = IIf(GetDrValue(pDrAuthority, "x0503IVD") = "", False, GetDrValue(pDrAuthority, "x0503IVD"))
        vpSec0503IVDSeller = IIf(GetDrValue(pDrAuthority, "x0503IVDSeller") = "", False, GetDrValue(pDrAuthority, "x0503IVDSeller"))
        vpSec0503IVDBuyer = IIf(GetDrValue(pDrAuthority, "x0503IVDBuyer") = "", False, GetDrValue(pDrAuthority, "x0503IVDBuyer"))
        vpSec0503IVDF4Vehicle = IIf(GetDrValue(pDrAuthority, "x0503IVDF4Vehicle") = "", False, GetDrValue(pDrAuthority, "x0503IVDF4Vehicle"))
        vpSec0503IVDPurAgmtDetails = IIf(GetDrValue(pDrAuthority, "x0503IVDPurAgmtDetails") = "", False, GetDrValue(pDrAuthority, "x0503IVDPurAgmtDetails"))
        vpSec0503IVDSoDetails = IIf(GetDrValue(pDrAuthority, "x0503IVDSoDetails") = "", False, GetDrValue(pDrAuthority, "x0503IVDSoDetails"))
        vpSec0503IVDDetails = IIf(GetDrValue(pDrAuthority, "x0503IVDDetails") = "", False, GetDrValue(pDrAuthority, "x0503IVDDetails"))
        vpSec0503IVDSalesAgmtDetails = IIf(GetDrValue(pDrAuthority, "x0503IVDSalesAgmtDetails") = "", False, GetDrValue(pDrAuthority, "x0503IVDSalesAgmtDetails"))

        vpSec0503SO = IIf(GetDrValue(pDrAuthority, "x0503SO") = "", False, GetDrValue(pDrAuthority, "x0503SO"))
        vpSec0503SOAdd = IIf(GetDrValue(pDrAuthority, "x0503SOAdd") = "", False, GetDrValue(pDrAuthority, "x0503SOAdd"))
        vpSec0503SOInsert = IIf(GetDrValue(pDrAuthority, "x0503SOInsert") = "", False, GetDrValue(pDrAuthority, "x0503SOInsert"))
        vpSec0503SOCopyAdd = IIf(GetDrValue(pDrAuthority, "x0503SOCopyAdd") = "", False, GetDrValue(pDrAuthority, "x0503SOCopyAdd"))
        vpSec0503SOEdit = IIf(GetDrValue(pDrAuthority, "x0503SOEdit") = "", False, GetDrValue(pDrAuthority, "x0503SOEdit"))
        vpSec0503SODelete = IIf(GetDrValue(pDrAuthority, "x0503SODelete") = "", False, GetDrValue(pDrAuthority, "x0503SODelete"))
        vpSec0503SOPrint = IIf(GetDrValue(pDrAuthority, "x0503SOPrint") = "", False, GetDrValue(pDrAuthority, "x0503SOPrint"))
        vpSec0503SOChSt = IIf(GetDrValue(pDrAuthority, "x0503SOChSt") = "", False, GetDrValue(pDrAuthority, "x0503SOChSt"))
        vpSec0503SOUpdate = IIf(GetDrValue(pDrAuthority, "x0503SOUpdate") = "", False, GetDrValue(pDrAuthority, "x0503SOUpdate"))
        vpSec0503SOReverse = IIf(GetDrValue(pDrAuthority, "x0503SOReverse") = "", False, GetDrValue(pDrAuthority, "x0503SOReverse"))
        vpSec0503SOViewAll = IIf(GetDrValue(pDrAuthority, "x0503SOViewAll") = "", False, GetDrValue(pDrAuthority, "x0503SOViewAll"))
        vpSec0503SODeleteDet = IIf(GetDrValue(pDrAuthority, "x0503SODeleteDet") = "", False, GetDrValue(pDrAuthority, "x0503SODeleteDet"))
        vpSec0503SOEDocumentAccess = IIf(GetDrValue(pDrAuthority, "x0503SOEDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x0503SOEDocumentAccess"))
        vpSec0503SOEDocumentAdd = IIf(GetDrValue(pDrAuthority, "x0503SOEDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x0503SOEDocumentAdd"))
        vpSec0503SOEDocumentEdit = IIf(GetDrValue(pDrAuthority, "x0503SOEDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x0503SOEDocumentEdit"))
        vpSec0503SOEDocumentDelete = IIf(GetDrValue(pDrAuthority, "x0503SOEDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x0503SOEDocumentDelete"))
        vpSec0503SOViewAllContact = IIf(GetDrValue(pDrAuthority, "x0503SOViewAllContact") = "", False, GetDrValue(pDrAuthority, "x0503SOViewAllContact"))
        vpSec0503SA = IIf(GetDrValue(pDrAuthority, "x0503SA") = "", False, GetDrValue(pDrAuthority, "x0503SA"))
        vpSec0503SAEdit = IIf(GetDrValue(pDrAuthority, "x0503SAEdit") = "", False, GetDrValue(pDrAuthority, "x0503SAEdit"))
        vpSec0503SAPrint = IIf(GetDrValue(pDrAuthority, "x0503SAPrint") = "", False, GetDrValue(pDrAuthority, "x0503SAPrint"))
        vpSec0503SAPrintF7 = IIf(GetDrValue(pDrAuthority, "x0503SAPrintF7") = "", False, GetDrValue(pDrAuthority, "x0503SAPrintF7"))
        vpSec0503SAChSt = IIf(GetDrValue(pDrAuthority, "x0503SAChSt") = "", False, GetDrValue(pDrAuthority, "x0503SAChSt"))
        vpSec0503SAUpdate = IIf(GetDrValue(pDrAuthority, "x0503SAUpdate") = "", False, GetDrValue(pDrAuthority, "x0503SAUpdate"))
        vpSec0503SAReverse = IIf(GetDrValue(pDrAuthority, "x0503SAReverse") = "", False, GetDrValue(pDrAuthority, "x0503SAReverse"))
        vpSec0503SAPostAcc = IIf(GetDrValue(pDrAuthority, "x0503SAPostAcc") = "", False, GetDrValue(pDrAuthority, "x0503SAPostAcc"))
        vpSec0503SAUnpostAcc = IIf(GetDrValue(pDrAuthority, "x0503SAUnpostAcc") = "", False, GetDrValue(pDrAuthority, "x0503SAUnpostAcc"))
        vpSec0503SATotalDue = IIf(GetDrValue(pDrAuthority, "x0503SATotalDue") = "", False, GetDrValue(pDrAuthority, "x0503SATotalDue"))
        vpSec0503SAViewAll = IIf(GetDrValue(pDrAuthority, "x0503SAViewAll") = "", False, GetDrValue(pDrAuthority, "x0503SAViewAll"))
        vpSec0503SASettled = IIf(GetDrValue(pDrAuthority, "x0503SASettled") = "", False, GetDrValue(pDrAuthority, "x0503SASettled"))
        vpSec0503SADetails = IIf(GetDrValue(pDrAuthority, "x0503SADetails") = "", False, GetDrValue(pDrAuthority, "x0503SADetails"))
        vpSec0503SAFinComm = IIf(GetDrValue(pDrAuthority, "x0503SAFinComm") = "", False, GetDrValue(pDrAuthority, "x0503SAFinComm"))
        vpSec0503SARecalculate = IIf(GetDrValue(pDrAuthority, "x0503SARecalculate") = "", False, GetDrValue(pDrAuthority, "x0503SARecalculate"))
        vpSec0503SAEDocumentAccess = IIf(GetDrValue(pDrAuthority, "x0503SAEDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x0503SAEDocumentAccess"))
        vpSec0503SAEDocumentAdd = IIf(GetDrValue(pDrAuthority, "x0503SAEDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x0503SAEDocumentAdd"))
        vpSec0503SAEDocumentEdit = IIf(GetDrValue(pDrAuthority, "x0503SAEDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x0503SAEDocumentEdit"))
        vpSec0503SAEDocumentDelete = IIf(GetDrValue(pDrAuthority, "x0503SAEDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x0503SAEDocumentDelete"))

        vpSec0503VSM = IIf(GetDrValue(pDrAuthority, "x0503VSM") = "", False, GetDrValue(pDrAuthority, "x0503VSM"))
        vpSec0503VSMPrint = IIf(GetDrValue(pDrAuthority, "x0503VSMPrint") = "", False, GetDrValue(pDrAuthority, "x0503VSMPrint"))
        vpSec0503VSMChSt = IIf(GetDrValue(pDrAuthority, "x0503VSMChSt") = "", False, GetDrValue(pDrAuthority, "x0503VSMChSt"))
        vpSec0503VSMFinalise = IIf(GetDrValue(pDrAuthority, "x0503VSMFinalise") = "", False, GetDrValue(pDrAuthority, "x0503VSMFinalise"))
        vpSec0503VSMNote = IIf(GetDrValue(pDrAuthority, "x0503VSMNote") = "", False, GetDrValue(pDrAuthority, "x0503VSMNote"))
        vpSec0503VSMSummaryDetails = IIf(GetDrValue(pDrAuthority, "x0503VSMSummaryDetails") = "", False, GetDrValue(pDrAuthority, "x0503VSMSummaryDetails"))

        '[RAGU] 20130607 ST201306-000004

        vpSec0503VSMMiscCharges = IIf(GetDrValue(pDrAuthority, "x0503VSMMiscCharges") = "", False, GetDrValue(pDrAuthority, "x0503VSMMiscCharges"))
        vpSec0503VSMParkingCharges = IIf(GetDrValue(pDrAuthority, "x0503VSMParkingCharges") = "", False, GetDrValue(pDrAuthority, "x0503VSMParkingCharges"))
        vpSec0503VSMCostSummary = IIf(GetDrValue(pDrAuthority, "x0503VSMCostSummary") = "", False, GetDrValue(pDrAuthority, "x0503VSMCostSummary"))
        vpSec0503ProfitLoss = IIf(GetDrValue(pDrAuthority, "x0503ProfitLoss") = "", False, GetDrValue(pDrAuthority, "x0503ProfitLoss"))

        vpSec0503VTB = IIf(GetDrValue(pDrAuthority, "x0503VTB") = "", False, GetDrValue(pDrAuthority, "x0503VTB"))
        vpSec0503VTBProcess = IIf(GetDrValue(pDrAuthority, "x0503VTBProcess") = "", False, GetDrValue(pDrAuthority, "x0503VTBProcess"))
        vpSec0503VTBBrandAnalysis = IIf(GetDrValue(pDrAuthority, "x0503VTBBrandAnalysis") = "", False, GetDrValue(pDrAuthority, "x0503VTBBrandAnalysis"))
        vpSec0503VTBModelAnalysis = IIf(GetDrValue(pDrAuthority, "x0503VTBModelAnalysis") = "", False, GetDrValue(pDrAuthority, "x0503VTBModelAnalysis"))
        vpSec0503VTBSalesmanAnalysis = IIf(GetDrValue(pDrAuthority, "x0503VTBSalesmanAnalysis") = "", False, GetDrValue(pDrAuthority, "x0503VTBSalesmanAnalysis"))
        vpSec0503VTBBrokerAnalysis = IIf(GetDrValue(pDrAuthority, "x0503VTBBrokerAnalysis") = "", False, GetDrValue(pDrAuthority, "x0503VTBBrokerAnalysis"))
        vpSec0503VTBBusinessAnalysis = IIf(GetDrValue(pDrAuthority, "x0503VTBBusinessAnalysis") = "", False, GetDrValue(pDrAuthority, "x0503VTBBusinessAnalysis"))
        vpSec0503Report = IIf(GetDrValue(pDrAuthority, "x0503Report") = "", False, GetDrValue(pDrAuthority, "x0503Report"))

        vpSec0503VRM = IIf(GetDrValue(pDrAuthority, "x0503VRM") = "", False, GetDrValue(pDrAuthority, "x0503VRM"))



        ' 0504 -MI
        vpSec0504 = IIf(GetDrValue(pDrAuthority, "x0504") = "", False, GetDrValue(pDrAuthority, "x0504"))
        vpSec0504Add = IIf(GetDrValue(pDrAuthority, "x0504Add") = "", False, GetDrValue(pDrAuthority, "x0504Add"))
        vpSec0504Edit = IIf(GetDrValue(pDrAuthority, "x0504Edit") = "", False, GetDrValue(pDrAuthority, "x0504Edit"))
        vpSec0504Delete = IIf(GetDrValue(pDrAuthority, "x0504Delete") = "", False, GetDrValue(pDrAuthority, "x0504Delete"))
        vpSec0504Print = IIf(GetDrValue(pDrAuthority, "x0504Print") = "", False, GetDrValue(pDrAuthority, "x0504Print"))
        vpSec0504ChSt = IIf(GetDrValue(pDrAuthority, "x0504ChSt") = "", False, GetDrValue(pDrAuthority, "x0504ChSt"))
        vpSec0504Update = IIf(GetDrValue(pDrAuthority, "x0504Update") = "", False, GetDrValue(pDrAuthority, "x0504Update"))
        vpSec0504Reverse = IIf(GetDrValue(pDrAuthority, "x0504Reverse") = "", False, GetDrValue(pDrAuthority, "x0504Reverse"))
        vpSec0504Renewal = IIf(GetDrValue(pDrAuthority, "x0504Renewal") = "", False, GetDrValue(pDrAuthority, "x0504Renewal"))
        vpSec0504Renew = IIf(GetDrValue(pDrAuthority, "x0504Renew") = "", False, GetDrValue(pDrAuthority, "x0504Renew"))
        vpSec0504Endorse = IIf(GetDrValue(pDrAuthority, "x0504Endorse") = "", False, GetDrValue(pDrAuthority, "x0504Endorse"))
        vpSec0504Transfer = IIf(GetDrValue(pDrAuthority, "x0504Transfer") = "", False, GetDrValue(pDrAuthority, "x0504Transfer"))
        vpSec0504PostAcc = IIf(GetDrValue(pDrAuthority, "x0504PostAcc") = "", False, GetDrValue(pDrAuthority, "x0504PostAcc"))
        vpSec0504UnPostAcc = IIf(GetDrValue(pDrAuthority, "x0504UnPostAcc") = "", False, GetDrValue(pDrAuthority, "x0504UnPostAcc"))
        vpSec0504PoliEdit = IIf(GetDrValue(pDrAuthority, "x0504PoliEdit") = "", False, GetDrValue(pDrAuthority, "x0504PoliEdit"))
        vpSec0504PoliRecal = IIf(GetDrValue(pDrAuthority, "x0504PoliRecal") = "", False, GetDrValue(pDrAuthority, "x0504PoliRecal"))
        vpSec0504PoliClaim = IIf(GetDrValue(pDrAuthority, "x0504PoliClaim") = "", False, GetDrValue(pDrAuthority, "x0504PoliClaim"))
        vpSec0504ClaimAdd = IIf(GetDrValue(pDrAuthority, "x0504ClaimAdd") = "", False, GetDrValue(pDrAuthority, "x0504ClaimAdd"))
        vpSec0504ClaimEdit = IIf(GetDrValue(pDrAuthority, "x0504ClaimEdit") = "", False, GetDrValue(pDrAuthority, "x0504ClaimEdit"))
        vpSec0504ClaimDelete = IIf(GetDrValue(pDrAuthority, "x0504ClaimDelete") = "", False, GetDrValue(pDrAuthority, "x0504ClaimDelete"))
        vpSec0504Report = IIf(GetDrValue(pDrAuthority, "x0504Reports") = "", False, GetDrValue(pDrAuthority, "x0504Reports"))
        vpSec0504EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x0504EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x0504EDocumentAccess"))
        vpSec0504EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x0504EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x0504EDocumentAdd"))
        vpSec0504EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x0504EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x0504EDocumentEdit"))
        vpSec0504EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x0504EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x0504EDocumentDelete"))
        vpSec0504ShowOurComm = IIf(GetDrValue(pDrAuthority, "x0504ShowOurComm") = "", False, GetDrValue(pDrAuthority, "x0504ShowOurComm"))
        vpSec0504ShowReferrerComm = IIf(GetDrValue(pDrAuthority, "x0504ShowReferrerComm") = "", False, GetDrValue(pDrAuthority, "x0504ShowReferrerComm"))
        vpSec0504ShowIncentiveRebate = IIf(GetDrValue(pDrAuthority, "x0504ShowIncentiveRebate") = "", False, GetDrValue(pDrAuthority, "x0504ShowIncentiveRebate"))
        vpSec0504ShowPAndL = IIf(GetDrValue(pDrAuthority, "x0504ShowPAndL") = "", False, GetDrValue(pDrAuthority, "x0504ShowPAndL"))

        '[/CHRISTIAN] 20130604 ST201306-000006
        vpSec0504CopyAdd = IIf(GetDrValue(pDrAuthority, "x0504CopyAdd") = "", False, GetDrValue(pDrAuthority, "x0504CopyAdd"))
        vpSec0504EditRemarks = IIf(GetDrValue(pDrAuthority, "x0504EditRemarks") = "", False, GetDrValue(pDrAuthority, "x0504EditRemarks"))
        '[CHRISTIAN/] 20130604 ST201306-000006

        '[/chengwenkai]st201305-98 1105 21052013
        vpSec0504Quote = IIf(GetDrValue(pDrAuthority, "x0504Quote") = "", False, GetDrValue(pDrAuthority, "x0504Quote"))
        vpSec0504QuoteAdd = IIf(GetDrValue(pDrAuthority, "x0504QuoteAdd") = "", False, GetDrValue(pDrAuthority, "x0504QuoteAdd"))
        vpSec0504QuoteEdit = IIf(GetDrValue(pDrAuthority, "x0504QuoteEdit") = "", False, GetDrValue(pDrAuthority, "x0504QuoteEdit"))
        vpSec0504QuoteDelete = IIf(GetDrValue(pDrAuthority, "x0504QuoteDelete") = "", False, GetDrValue(pDrAuthority, "x0504QuoteDelete"))
        vpSec0504QuotePrint = IIf(GetDrValue(pDrAuthority, "x0504QuotePrint") = "", False, GetDrValue(pDrAuthority, "x0504QuotePrint"))
        vpSec0504QuoteChst = IIf(GetDrValue(pDrAuthority, "x0504QuoteChSt") = "", False, GetDrValue(pDrAuthority, "x0504QuoteChSt"))
        vpSec0504QuoteUpdate = IIf(GetDrValue(pDrAuthority, "x0504QuoteUpdate") = "", False, GetDrValue(pDrAuthority, "x0504QuoteUpdate"))
        vpSec0504QuoteReverse = IIf(GetDrValue(pDrAuthority, "x0504QuoteReverse") = "", False, GetDrValue(pDrAuthority, "x0504QuoteReverse"))
        vpSec0504QuoteEDocumentAccess = IIf(GetDrValue(pDrAuthority, "x0504QuoteEDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x0504QuoteEDocumentAccess"))
        vpSec0504QuoteEDocumentAdd = IIf(GetDrValue(pDrAuthority, "x0504QuoteEDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x0504QuoteEDocumentAdd"))
        vpSec0504QuoteEDocumentEdit = IIf(GetDrValue(pDrAuthority, "x0504QuoteEDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x0504QuoteEDocumentEdit"))
        vpSec0504QuoteEDocumentDelete = IIf(GetDrValue(pDrAuthority, "x0504QuoteEDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x0504QuoteEDocumentDelete"))
        '[chengwenkai/]st201305-98 1105 21052013


        ' 0505 -BD
        vpSec0505 = IIf(GetDrValue(pDrAuthority, "x0505") = "", False, GetDrValue(pDrAuthority, "x0505"))
        vpSec0505Add = IIf(GetDrValue(pDrAuthority, "x0505Add") = "", False, GetDrValue(pDrAuthority, "x0505Add"))
        vpSec0505Edit = IIf(GetDrValue(pDrAuthority, "x0505Edit") = "", False, GetDrValue(pDrAuthority, "x0505Edit"))
        vpSec0505Delete = IIf(GetDrValue(pDrAuthority, "x0505Delete") = "", False, GetDrValue(pDrAuthority, "x0505Delete"))
        vpSec0505Print = IIf(GetDrValue(pDrAuthority, "x0505Print") = "", False, GetDrValue(pDrAuthority, "x0505Print"))
        vpSec0505Recalc = IIf(GetDrValue(pDrAuthority, "x0505Recalc") = "", False, GetDrValue(pDrAuthority, "x0505Recalc"))
        vpSec0505CheckStatement = IIf(GetDrValue(pDrAuthority, "x0505CheckStatement") = "", False, GetDrValue(pDrAuthority, "x0505CheckStatement"))
        vpSec0505TransReverse = IIf(GetDrValue(pDrAuthority, "x0505TransReverse") = "", False, GetDrValue(pDrAuthority, "x0505TransReverse"))
        vpSec0505TransDelete = IIf(GetDrValue(pDrAuthority, "x0505TransDelete") = "", False, GetDrValue(pDrAuthority, "x0505TransDelete"))
        vpSec0505AddInst = IIf(GetDrValue(pDrAuthority, "x0505AddInst") = "", False, GetDrValue(pDrAuthority, "x0505AddInst"))
        vpSec0505AddSett = IIf(GetDrValue(pDrAuthority, "x0505AddSett") = "", False, GetDrValue(pDrAuthority, "x0505AddSett"))
        vpSec0505TransEdit = IIf(GetDrValue(pDrAuthority, "x0505TransEdit") = "", False, GetDrValue(pDrAuthority, "x0505TransEdit"))
        vpSec0505TransVoid = IIf(GetDrValue(pDrAuthority, "x0505TransVoid") = "", False, GetDrValue(pDrAuthority, "x0505TransVoid"))
        vpSec0505TransUpdate = IIf(GetDrValue(pDrAuthority, "x0505TransUpdate") = "", False, GetDrValue(pDrAuthority, "x0505TransUpdate"))
        vpSec0505Report = IIf(GetDrValue(pDrAuthority, "x0505Report") = "", False, GetDrValue(pDrAuthority, "x0505Report"))

        ' 0506 -CLIENT INFO
        vpSec0506 = IIf(GetDrValue(pDrAuthority, "x0506") = "", False, GetDrValue(pDrAuthority, "x0506"))
        vpSec0506Add = IIf(GetDrValue(pDrAuthority, "x0506Add") = "", False, GetDrValue(pDrAuthority, "x0506Add"))
        vpSec0506Edit = IIf(GetDrValue(pDrAuthority, "x0506Edit") = "", False, GetDrValue(pDrAuthority, "x0506Edit"))
        vpSec0506Delete = IIf(GetDrValue(pDrAuthority, "x0506Delete") = "", False, GetDrValue(pDrAuthority, "x0506Delete"))
        vpSec0506SMS = IIf(GetDrValue(pDrAuthority, "x0506SMS") = "", False, GetDrValue(pDrAuthority, "x0506SMS"))
        vpSec0506Web = IIf(GetDrValue(pDrAuthority, "x0506Web") = "", False, GetDrValue(pDrAuthority, "x0506Web"))

        '[RAGU]20130618 ST201303-71
        vpSec0506ViewAll = IIf(GetDrValue(pDrAuthority, "x0506ViewAll") = "", False, GetDrValue(pDrAuthority, "x0506ViewAll"))
        '[/sen] 20140602 ST201405-000298
        vpSec0506UnPostZa = IIf(GetDrValue(pDrAuthority, "x0506UnPostZa") = "", False, GetDrValue(pDrAuthority, "x0506UnPostZa"))
        '[sen/] 20140602 ST201405-000298

        ' 0507 -FINANCE BANK
        vpSec0507 = IIf(GetDrValue(pDrAuthority, "x0507") = "", False, GetDrValue(pDrAuthority, "x0507"))
        vpSec0507Add = IIf(GetDrValue(pDrAuthority, "x0507Add") = "", False, GetDrValue(pDrAuthority, "x0507Add"))
        vpSec0507Edit = IIf(GetDrValue(pDrAuthority, "x0507Edit") = "", False, GetDrValue(pDrAuthority, "x0507Edit"))
        vpSec0507Delete = IIf(GetDrValue(pDrAuthority, "x0507Delete") = "", False, GetDrValue(pDrAuthority, "x0507Delete"))
        vpSec0507BankDet = IIf(GetDrValue(pDrAuthority, "x0507BankDet") = "", False, GetDrValue(pDrAuthority, "x0507BankDet"))
        vpSec0507DetAdd = IIf(GetDrValue(pDrAuthority, "x0507DetAdd") = "", False, GetDrValue(pDrAuthority, "x0507DetAdd"))
        vpSec0507DetEdit = IIf(GetDrValue(pDrAuthority, "x0507DetEdit") = "", False, GetDrValue(pDrAuthority, "x0507DetEdit"))
        vpSec0507DetDelete = IIf(GetDrValue(pDrAuthority, "x0507DetDelete") = "", False, GetDrValue(pDrAuthority, "x0507DetDelete"))
        ' 0508 -INSURANCE COMPANY
        vpSec0508 = IIf(GetDrValue(pDrAuthority, "x0508") = "", False, GetDrValue(pDrAuthority, "x0508"))
        vpSec0508Add = IIf(GetDrValue(pDrAuthority, "x0508Add") = "", False, GetDrValue(pDrAuthority, "x0508Add"))
        vpSec0508Edit = IIf(GetDrValue(pDrAuthority, "x0508Edit") = "", False, GetDrValue(pDrAuthority, "x0508Edit"))
        vpSec0508Delete = IIf(GetDrValue(pDrAuthority, "x0508Delete") = "", False, GetDrValue(pDrAuthority, "x0508Delete"))
        ' 0509 -DSSB
        vpSec0509 = IIf(GetDrValue(pDrAuthority, "x0509") = "", False, GetDrValue(pDrAuthority, "x0509"))
        vpSec0509Add = IIf(GetDrValue(pDrAuthority, "x0509Add") = "", False, GetDrValue(pDrAuthority, "x0509Add"))
        vpSec0509Edit = IIf(GetDrValue(pDrAuthority, "x0509Edit") = "", False, GetDrValue(pDrAuthority, "x0509Edit"))
        vpSec0509Delete = IIf(GetDrValue(pDrAuthority, "x0509Delete") = "", False, GetDrValue(pDrAuthority, "x0509Delete"))
        vpSec0509ChangeCode = IIf(GetDrValue(pDrAuthority, "x0509ChangeCode") = "", False, GetDrValue(pDrAuthority, "x0509ChangeCode"))
        ' 0510 -INSURANCE NATURE
        vpSec0510 = IIf(GetDrValue(pDrAuthority, "x0510") = "", False, GetDrValue(pDrAuthority, "x0510"))
        vpSec0510Add = IIf(GetDrValue(pDrAuthority, "x0510Add") = "", False, GetDrValue(pDrAuthority, "x0510Add"))
        vpSec0510Edit = IIf(GetDrValue(pDrAuthority, "x0510Edit") = "", False, GetDrValue(pDrAuthority, "x0510Edit"))
        vpSec0510Delete = IIf(GetDrValue(pDrAuthority, "x0510Delete") = "", False, GetDrValue(pDrAuthority, "x0510Delete"))
        ' 0511 -POLICE STATION
        vpSec0511 = IIf(GetDrValue(pDrAuthority, "x0511") = "", False, GetDrValue(pDrAuthority, "x0511"))
        vpSec0511Add = IIf(GetDrValue(pDrAuthority, "x0511Add") = "", False, GetDrValue(pDrAuthority, "x0511Add"))
        vpSec0511Edit = IIf(GetDrValue(pDrAuthority, "x0511Edit") = "", False, GetDrValue(pDrAuthority, "x0511Edit"))
        vpSec0511Delete = IIf(GetDrValue(pDrAuthority, "x0511Delete") = "", False, GetDrValue(pDrAuthority, "x0511Delete"))
        ' 0512 -VEHICLE TYPE
        vpSec0512 = IIf(GetDrValue(pDrAuthority, "x0512") = "", False, GetDrValue(pDrAuthority, "x0512"))
        vpSec0512Add = IIf(GetDrValue(pDrAuthority, "x0512Add") = "", False, GetDrValue(pDrAuthority, "x0512Add"))
        vpSec0512Edit = IIf(GetDrValue(pDrAuthority, "x0512Edit") = "", False, GetDrValue(pDrAuthority, "x0512Edit"))
        vpSec0512Delete = IIf(GetDrValue(pDrAuthority, "x0512Delete") = "", False, GetDrValue(pDrAuthority, "x0512Delete"))
        ' 0513 -VEHICLE CLASS
        vpSec0513 = IIf(GetDrValue(pDrAuthority, "x0513") = "", False, GetDrValue(pDrAuthority, "x0513"))
        vpSec0513Add = IIf(GetDrValue(pDrAuthority, "x0513Add") = "", False, GetDrValue(pDrAuthority, "x0513Add"))
        vpSec0513Edit = IIf(GetDrValue(pDrAuthority, "x0513Edit") = "", False, GetDrValue(pDrAuthority, "x0513Edit"))
        vpSec0513Delete = IIf(GetDrValue(pDrAuthority, "x0513Delete") = "", False, GetDrValue(pDrAuthority, "x0513Delete"))
        ' 0514 -VEHICLE MAKE MODEL
        vpSec0514 = IIf(GetDrValue(pDrAuthority, "x0514") = "", False, GetDrValue(pDrAuthority, "x0514"))
        vpSec0514Add = IIf(GetDrValue(pDrAuthority, "x0514Add") = "", False, GetDrValue(pDrAuthority, "x0514Add"))
        vpSec0514Edit = IIf(GetDrValue(pDrAuthority, "x0514Edit") = "", False, GetDrValue(pDrAuthority, "x0514Edit"))
        vpSec0514Delete = IIf(GetDrValue(pDrAuthority, "x0514Delete") = "", False, GetDrValue(pDrAuthority, "x0514Delete"))
        ' 0515 -VEHICLE COST LEDGER TYPE
        vpSec0515 = IIf(GetDrValue(pDrAuthority, "x0515") = "", False, GetDrValue(pDrAuthority, "x0515"))
        vpSec0515Add = IIf(GetDrValue(pDrAuthority, "x0515Add") = "", False, GetDrValue(pDrAuthority, "x0515Add"))
        vpSec0515Edit = IIf(GetDrValue(pDrAuthority, "x0515Edit") = "", False, GetDrValue(pDrAuthority, "x0515Edit"))
        vpSec0515Delete = IIf(GetDrValue(pDrAuthority, "x0515Delete") = "", False, GetDrValue(pDrAuthority, "x0515Delete"))
        ' 0516 -S.O. SALES DETAILS
        vpSec0516 = IIf(GetDrValue(pDrAuthority, "x0516") = "", False, GetDrValue(pDrAuthority, "x0516"))
        vpSec0516Edit = IIf(GetDrValue(pDrAuthority, "x0516Edit") = "", False, GetDrValue(pDrAuthority, "x0516Edit"))
        ' 0517 -PROMOTION TYPE
        vpSec0517 = IIf(GetDrValue(pDrAuthority, "x0517") = "", False, GetDrValue(pDrAuthority, "x0517"))
        vpSec0517Add = IIf(GetDrValue(pDrAuthority, "x0517Add") = "", False, GetDrValue(pDrAuthority, "x0517Add"))
        vpSec0517Edit = IIf(GetDrValue(pDrAuthority, "x0517Edit") = "", False, GetDrValue(pDrAuthority, "x0517Edit"))
        vpSec0517Delete = IIf(GetDrValue(pDrAuthority, "x0517Delete") = "", False, GetDrValue(pDrAuthority, "x0517Delete"))
        ' 0518 -VEHICLE INFORMATION
        vpSec0518 = IIf(GetDrValue(pDrAuthority, "x0518") = "", False, GetDrValue(pDrAuthority, "x0518"))
        vpSec0518Add = IIf(GetDrValue(pDrAuthority, "x0518Add") = "", False, GetDrValue(pDrAuthority, "x0518Add"))
        vpSec0518Edit = IIf(GetDrValue(pDrAuthority, "x0518Edit") = "", False, GetDrValue(pDrAuthority, "x0518Edit"))
        vpSec0518Delete = IIf(GetDrValue(pDrAuthority, "x0518Delete") = "", False, GetDrValue(pDrAuthority, "x0518Delete"))
        vpSec0518CopyAdd = IIf(GetDrValue(pDrAuthority, "x0518CopyAdd") = "", False, GetDrValue(pDrAuthority, "x0518CopyAdd"))
        vpSec0518Rev = IIf(GetDrValue(pDrAuthority, "x0518Rev") = "", False, GetDrValue(pDrAuthority, "x0518Rev"))
        '[RAGU]20130613 ST201303-71
        vpSec0518ViewAll = IIf(GetDrValue(pDrAuthority, "x0518ViewAll") = "", False, GetDrValue(pDrAuthority, "x0518ViewAll"))

        ' 0519 -BLACK LISTING
        vpSec0519 = IIf(GetDrValue(pDrAuthority, "x0519") = "", False, GetDrValue(pDrAuthority, "x0519"))
        vpSec0519Add = IIf(GetDrValue(pDrAuthority, "x0519Add") = "", False, GetDrValue(pDrAuthority, "x0519Add"))
        vpSec0519Edit = IIf(GetDrValue(pDrAuthority, "x0519Edit") = "", False, GetDrValue(pDrAuthority, "x0519Edit"))
        vpSec0519Delete = IIf(GetDrValue(pDrAuthority, "x0519Delete") = "", False, GetDrValue(pDrAuthority, "x0519Delete"))
        ' 0520 -WITNESS LISTING
        vpSec0520 = IIf(GetDrValue(pDrAuthority, "x0520") = "", False, GetDrValue(pDrAuthority, "x0520"))
        ' 0521 -BRANCH TYPE
        vpSec0521 = IIf(GetDrValue(pDrAuthority, "x0521") = "", False, GetDrValue(pDrAuthority, "x0521"))
        vpSec0521Add = IIf(GetDrValue(pDrAuthority, "x0521Add") = "", False, GetDrValue(pDrAuthority, "x0521Add"))
        vpSec0521Edit = IIf(GetDrValue(pDrAuthority, "x0521Edit") = "", False, GetDrValue(pDrAuthority, "x0521Edit"))
        vpSec0521Delete = IIf(GetDrValue(pDrAuthority, "x0521Delete") = "", False, GetDrValue(pDrAuthority, "x0521Delete"))
        ' 0522 -REFERENCE REPORT
        vpSec0522 = IIf(GetDrValue(pDrAuthority, "x0522") = "", False, GetDrValue(pDrAuthority, "x0522"))
        vpSec0522Reports = IIf(GetDrValue(pDrAuthority, "x0522Reports") = "", False, GetDrValue(pDrAuthority, "x0522Reports"))
        ' 0523 -CHANGE KEY NUMBER
        vpSec0523 = IIf(GetDrValue(pDrAuthority, "x0523") = "", False, GetDrValue(pDrAuthority, "x0523"))
        vpSec0523Add = IIf(GetDrValue(pDrAuthority, "x0523Add") = "", False, GetDrValue(pDrAuthority, "x0523Add"))
        vpSec0523Edit = IIf(GetDrValue(pDrAuthority, "x0523Edit") = "", False, GetDrValue(pDrAuthority, "x0523Edit"))
        vpSec0523ChSt = IIf(GetDrValue(pDrAuthority, "x0523ChSt") = "", False, GetDrValue(pDrAuthority, "x0523ChSt"))
        vpSec0523Process = IIf(GetDrValue(pDrAuthority, "x0523Process") = "", False, GetDrValue(pDrAuthority, "x0523Process"))
        vpSec0523ProcessOtherCompany = IIf(GetDrValue(pDrAuthority, "x0523ProcessOtherCompany") = "", False, GetDrValue(pDrAuthority, "x0523ProcessOtherCompany"))

        ' 0524 -CHANGE MESSAGE
        vpSec0524 = IIf(GetDrValue(pDrAuthority, "x0524") = "", False, GetDrValue(pDrAuthority, "x0524"))
        ' 0525 -YEAR END PROCESSING
        vpSec0525 = IIf(GetDrValue(pDrAuthority, "x0525") = "", False, GetDrValue(pDrAuthority, "x0525"))

        ' 0526 -HAG
        vpSec0526 = IIf(GetDrValue(pDrAuthority, "x0526") = "", False, GetDrValue(pDrAuthority, "x0526"))
        vpSec0526Add = IIf(GetDrValue(pDrAuthority, "x0526Add") = "", False, GetDrValue(pDrAuthority, "x0526Add"))
        vpSec0526Insert = IIf(GetDrValue(pDrAuthority, "x0526Insert") = "", False, GetDrValue(pDrAuthority, "x0526Insert"))
        vpSec0526Edit = IIf(GetDrValue(pDrAuthority, "x0526Edit") = "", False, GetDrValue(pDrAuthority, "x0526Edit"))
        vpSec0526Delete = IIf(GetDrValue(pDrAuthority, "x0526Delete") = "", False, GetDrValue(pDrAuthority, "x0526Delete"))
        vpSec0526ChSt = IIf(GetDrValue(pDrAuthority, "x0526ChSt") = "", False, GetDrValue(pDrAuthority, "x0526ChSt"))
        vpSec0526Lock = IIf(GetDrValue(pDrAuthority, "x0526Lock") = "", False, GetDrValue(pDrAuthority, "x0526Lock"))
        vpSec0526F2Hirer = IIf(GetDrValue(pDrAuthority, "x0526F2Hirer") = "", False, GetDrValue(pDrAuthority, "x0526F2Hirer"))
        vpSec0526F4Vehicle = IIf(GetDrValue(pDrAuthority, "x0526F4Vehicle") = "", False, GetDrValue(pDrAuthority, "x0526F4Vehicle"))
        vpSec0526Guarantor = IIf(GetDrValue(pDrAuthority, "x0526Guarantor") = "", False, GetDrValue(pDrAuthority, "x0526Guarantor"))
        vpSec0526Report = IIf(GetDrValue(pDrAuthority, "x0526Report") = "", False, GetDrValue(pDrAuthority, "x0526Report"))
        vpSec0526HPRelatedForms = IIf(GetDrValue(pDrAuthority, "x0526HPRelatedForms") = "", False, GetDrValue(pDrAuthority, "x0526HPRelatedForms"))
        vpSec0526EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x0526EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x0526EDocumentAccess"))
        vpSec0526EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x0526EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x0526EDocumentAdd"))
        vpSec0526EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x0526EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x0526EDocumentEdit"))
        vpSec0526EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x0526EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x0526EDocumentDelete"))
        vpSec0526FinanceCommission = IIf(GetDrValue(pDrAuthority, "x0526FinanceCommission") = "", False, GetDrValue(pDrAuthority, "x0526FinanceCommission"))


        ' 0527 -FLOOR STOCK
        vpSec0527FLIN = IIf(GetDrValue(pDrAuthority, "x0527FLIN") = "", False, GetDrValue(pDrAuthority, "x0527FLIN"))
        vpSec0527FLINAdd = IIf(GetDrValue(pDrAuthority, "x0527FLINAdd") = "", False, GetDrValue(pDrAuthority, "x0527FLINAdd"))
        vpSec0527FLINEdit = IIf(GetDrValue(pDrAuthority, "x0527FLINEdit") = "", False, GetDrValue(pDrAuthority, "x0527FLINEdit"))
        vpSec0527FLINDelete = IIf(GetDrValue(pDrAuthority, "x0527FLINDelete") = "", False, GetDrValue(pDrAuthority, "x0527FLINDelete"))
        vpSec0527FLINPrint = IIf(GetDrValue(pDrAuthority, "x0527FLINPrint") = "", False, GetDrValue(pDrAuthority, "x0527FLINPrint"))
        vpSec0527FLINRecalculate = IIf(GetDrValue(pDrAuthority, "x0527FLINRecalculate") = "", False, GetDrValue(pDrAuthority, "x0527FLINRecalculate"))
        vpSec0527FLINInsert = IIf(GetDrValue(pDrAuthority, "x0527FLINInsert") = "", False, GetDrValue(pDrAuthority, "x0527FLINInsert"))
        vpSec0527FLINUpdate = IIf(GetDrValue(pDrAuthority, "x0527FLINUpdate") = "", False, GetDrValue(pDrAuthority, "x0527FLINUpdate"))
        vpSec0527FLINReverse = IIf(GetDrValue(pDrAuthority, "x0527FLINReverse") = "", False, GetDrValue(pDrAuthority, "x0527FLINReverse"))
        vpSec0527FLINLock = IIf(GetDrValue(pDrAuthority, "x0527FLINLock") = "", False, GetDrValue(pDrAuthority, "x0527FLINLock"))
        vpSec0527FLOTLock = IIf(GetDrValue(pDrAuthority, "x0527FLOTLock") = "", False, GetDrValue(pDrAuthority, "x0527FLOTLock"))
        vpSec0527FLINChSt = IIf(GetDrValue(pDrAuthority, "x0527FLINChSt") = "", False, GetDrValue(pDrAuthority, "x0527FLINChSt"))
        vpSec0527FLINTransaction = IIf(GetDrValue(pDrAuthority, "x0527FLINTransaction") = "", False, GetDrValue(pDrAuthority, "x0527FLINTransaction"))
        vpSec0527FLINCashFlow = IIf(GetDrValue(pDrAuthority, "x0527FLOTCashFlow") = "", False, GetDrValue(pDrAuthority, "x0527FLOTCashFlow"))


        vpSec0527FLOT = IIf(GetDrValue(pDrAuthority, "x0527FLOT") = "", False, GetDrValue(pDrAuthority, "x0527FLOT"))
        vpSec0527FLOTAdd = IIf(GetDrValue(pDrAuthority, "x0527FLOTAdd") = "", False, GetDrValue(pDrAuthority, "x0527FLOTAdd"))
        vpSec0527FLOTEdit = IIf(GetDrValue(pDrAuthority, "x0527FLOTEdit") = "", False, GetDrValue(pDrAuthority, "x0527FLOTEdit"))
        vpSec0527FLOTDelete = IIf(GetDrValue(pDrAuthority, "x0527FLOTDelete") = "", False, GetDrValue(pDrAuthority, "x0527FLOTDelete"))
        vpSec0527FLOTPrint = IIf(GetDrValue(pDrAuthority, "x0527FLOTPrint") = "", False, GetDrValue(pDrAuthority, "x0527FLOTPrint"))
        vpSec0527FLOTRecalculate = IIf(GetDrValue(pDrAuthority, "x0527FLOTRecalculate") = "", False, GetDrValue(pDrAuthority, "x0527FLOTRecalculate"))
        vpSec0527FLOTIntRecalculate = IIf(GetDrValue(pDrAuthority, "x0527FLOTIntRecalculate") = "", False, GetDrValue(pDrAuthority, "x0527FLOTIntRecalculate"))
        vpSec0527FLOTInsert = IIf(GetDrValue(pDrAuthority, "x0527FLOTInsert") = "", False, GetDrValue(pDrAuthority, "x0527FLOTInsert"))
        vpSec0527FLOTUpdate = IIf(GetDrValue(pDrAuthority, "x0527FLOTUpdate") = "", False, GetDrValue(pDrAuthority, "x0527FLOTUpdate"))
        vpSec0527FLOTReverse = IIf(GetDrValue(pDrAuthority, "x0527FLOTReverse") = "", False, GetDrValue(pDrAuthority, "x0527FLOTReverse"))
        vpSec0527FLOTChSt = IIf(GetDrValue(pDrAuthority, "x0527FLOTChSt") = "", False, GetDrValue(pDrAuthority, "x0527FLOTChSt"))
        vpSec0527FLOTTransaction = IIf(GetDrValue(pDrAuthority, "x0527FLOTTransaction") = "", False, GetDrValue(pDrAuthority, "x0527FLOTTransaction"))
        vpSec0527FLOTCashFlow = IIf(GetDrValue(pDrAuthority, "x0527FLINCashFlow") = "", False, GetDrValue(pDrAuthority, "x0527FLINCashFlow"))

        vpSec0527Report = IIf(GetDrValue(pDrAuthority, "x0527Report") = "", False, GetDrValue(pDrAuthority, "x0527Report"))

        vpSec0527OperationPerformance = IIf(GetDrValue(pDrAuthority, "x0527OperationPerformance") = "", False, GetDrValue(pDrAuthority, "x0527OperationPerformance"))
        vpSec0527OperationPerformanceGo = IIf(GetDrValue(pDrAuthority, "x0527OperationPerformanceGo") = "", False, GetDrValue(pDrAuthority, "x0527OperationPerformanceGo"))

        ' 0528 - LETTER OF UNDERTAKING MASTER
        vpSec0528 = IIf(GetDrValue(pDrAuthority, "x0528") = "", False, GetDrValue(pDrAuthority, "x0528"))
        vpSec0528Add = IIf(GetDrValue(pDrAuthority, "x0528Add") = "", False, GetDrValue(pDrAuthority, "x0528Add"))
        vpSec0528Insert = IIf(GetDrValue(pDrAuthority, "x0528Insert") = "", False, GetDrValue(pDrAuthority, "x0528Insert"))
        vpSec0528CopyAdd = IIf(GetDrValue(pDrAuthority, "x0528CopyAdd") = "", False, GetDrValue(pDrAuthority, "x0528CopyAdd"))
        vpSec0528Edit = IIf(GetDrValue(pDrAuthority, "x0528Edit") = "", False, GetDrValue(pDrAuthority, "x0528Edit"))
        vpSec0528ChSt = IIf(GetDrValue(pDrAuthority, "x0528ChSt") = "", False, GetDrValue(pDrAuthority, "x0528ChSt"))
        vpSec0528Print = IIf(GetDrValue(pDrAuthority, "x0528Print") = "", False, GetDrValue(pDrAuthority, "x0528Print"))
        vpSec0528Update = IIf(GetDrValue(pDrAuthority, "x0528Update") = "", False, GetDrValue(pDrAuthority, "x0528Update"))
        vpSec0528Reverse = IIf(GetDrValue(pDrAuthority, "x0528Reverse") = "", False, GetDrValue(pDrAuthority, "x0528Reverse"))
        vpSec0528F5Transaction = IIf(GetDrValue(pDrAuthority, "x0528F5Transaction") = "", False, GetDrValue(pDrAuthority, "x0528F5Transaction"))
        vpSec0528Recalculation = IIf(GetDrValue(pDrAuthority, "x0528Recalculation") = "", False, GetDrValue(pDrAuthority, "x0528Recalculation"))
        vpSec0528Note = IIf(GetDrValue(pDrAuthority, "x0528Note") = "", False, GetDrValue(pDrAuthority, "x0528Note"))
        vpSec0528GenerateInsertTrans = IIf(GetDrValue(pDrAuthority, "x0528GenerateInsertTrans") = "", False, GetDrValue(pDrAuthority, "x0528GenerateInsertTrans"))
        vpSec0528CostAdd = IIf(GetDrValue(pDrAuthority, "x0528CostAdd") = "", False, GetDrValue(pDrAuthority, "x0528CostAdd"))
        vpSec0528CostEdit = IIf(GetDrValue(pDrAuthority, "x0528CostEdit") = "", False, GetDrValue(pDrAuthority, "x0528CostEdit"))
        vpSec0528CostDelete = IIf(GetDrValue(pDrAuthority, "x0528CostDelete") = "", False, GetDrValue(pDrAuthority, "x0528CostDelete"))
        vpSec0528Report = IIf(GetDrValue(pDrAuthority, "x0528Report") = "", False, GetDrValue(pDrAuthority, "x0528Report"))
        '[HSUYT]20130109 ST201201-000047 To use for pLockMenu() in ZLU
        vpSec0528LockCollection = IIf(GetDrValue(pDrAuthority, "x0528LockCollection") = "", False, GetDrValue(pDrAuthority, "x0528LockCollection"))
        vpSec0528EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x0528EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x0528EDocumentAccess"))
        vpSec0528EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x0528EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x0528EDocumentAdd"))
        vpSec0528EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x0528EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x0528EDocumentEdit"))
        vpSec0528EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x0528EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x0528EDocumentDelete"))

        '\[END]
        'SETUP
        vpSec0529 = IIf(GetDrValue(pDrAuthority, "x0529") = "", False, GetDrValue(pDrAuthority, "x0529"))
        vpSec0529Edit = IIf(GetDrValue(pDrAuthority, "x0529Edit") = "", False, GetDrValue(pDrAuthority, "x0529Edit"))
        vpSec0530 = IIf(GetDrValue(pDrAuthority, "x0530") = "", False, GetDrValue(pDrAuthority, "x0530"))
        vpSec0530Add = IIf(GetDrValue(pDrAuthority, "x0530Add") = "", False, GetDrValue(pDrAuthority, "x0530Add"))
        vpSec0530CopyAdd = IIf(GetDrValue(pDrAuthority, "x0530CopyAdd") = "", False, GetDrValue(pDrAuthority, "x0530CopyAdd"))
        vpSec0530Edit = IIf(GetDrValue(pDrAuthority, "x0530Edit") = "", False, GetDrValue(pDrAuthority, "x0530Edit"))
        vpSec0530Delete = IIf(GetDrValue(pDrAuthority, "x0530Delete") = "", False, GetDrValue(pDrAuthority, "x0530Delete"))
        vpSec0530ChSt = IIf(GetDrValue(pDrAuthority, "x0530ChSt") = "", False, GetDrValue(pDrAuthority, "x0530ChSt"))
        vpSec0530RefreshLedger = IIf(GetDrValue(pDrAuthority, "x0530RefreshLedger") = "", False, GetDrValue(pDrAuthority, "x0530RefreshLedger"))
        vpSec0509Transaction = IIf(GetDrValue(pDrAuthority, "x0509Transaction") = "", False, GetDrValue(pDrAuthority, "x0509Transaction"))
        vpSec0506Transaction = IIf(GetDrValue(pDrAuthority, "x0506Transaction") = "", False, GetDrValue(pDrAuthority, "x0506Transaction"))

        'BUSINESS MANAGEMENT
        'CASH FLOW
        vpSec0531 = IIf(GetDrValue(pDrAuthority, "x0531") = "", False, GetDrValue(pDrAuthority, "x0531"))
        vpSec0531HPBD = IIf(GetDrValue(pDrAuthority, "x0531HPBD") = "", False, GetDrValue(pDrAuthority, "x0531HPBD"))
        vpSec0531HPBDAdd = IIf(GetDrValue(pDrAuthority, "x0531HPBDADD") = "", False, GetDrValue(pDrAuthority, "x0531HPBDADD"))
        vpSec0531HPBDEdit = IIf(GetDrValue(pDrAuthority, "x0531HPBDEDIT") = "", False, GetDrValue(pDrAuthority, "x0531HPBDEDIT"))
        vpSec0531HPBDDelete = IIf(GetDrValue(pDrAuthority, "x0531HPBDDELETE") = "", False, GetDrValue(pDrAuthority, "x0531HPBDDELETE"))
        vpSec0531VT = IIf(GetDrValue(pDrAuthority, "x0531VT") = "", False, GetDrValue(pDrAuthority, "x0531VT"))
        vpSec0531VTAdd = IIf(GetDrValue(pDrAuthority, "x0531VTADD") = "", False, GetDrValue(pDrAuthority, "x0531VTADD"))
        vpSec0531VTEdit = IIf(GetDrValue(pDrAuthority, "x0531VTEDIT") = "", False, GetDrValue(pDrAuthority, "x0531VTEDIT"))
        vpSec0531VTDelete = IIf(GetDrValue(pDrAuthority, "x0531VTDELETE") = "", False, GetDrValue(pDrAuthority, "x0531VTDELETE"))
        vpSec0531MI = IIf(GetDrValue(pDrAuthority, "x0531MI") = "", False, GetDrValue(pDrAuthority, "x0531MI"))
        vpSec0531MIAdd = IIf(GetDrValue(pDrAuthority, "x0531MIADD") = "", False, GetDrValue(pDrAuthority, "x0531MIADD"))
        vpSec0531MIEdit = IIf(GetDrValue(pDrAuthority, "x0531MIEDIT") = "", False, GetDrValue(pDrAuthority, "x0531MIEDIT"))
        vpSec0531MIDelete = IIf(GetDrValue(pDrAuthority, "x0531MIDELETE") = "", False, GetDrValue(pDrAuthority, "x0531MIDELETE"))
        vpSec0531FT = IIf(GetDrValue(pDrAuthority, "x0531FT") = "", False, GetDrValue(pDrAuthority, "x0531FT"))
        vpSec0531FTAdd = IIf(GetDrValue(pDrAuthority, "x0531FTADD") = "", False, GetDrValue(pDrAuthority, "x0531FTADD"))
        vpSec0531FTEdit = IIf(GetDrValue(pDrAuthority, "x0531FTEDIT") = "", False, GetDrValue(pDrAuthority, "x0531FTEDIT"))
        vpSec0531FTDelete = IIf(GetDrValue(pDrAuthority, "x0531FTDELETE") = "", False, GetDrValue(pDrAuthority, "x0531FTDELETE"))
        vpSec0531HPAG = IIf(GetDrValue(pDrAuthority, "x0531HPAG") = "", False, GetDrValue(pDrAuthority, "x0531HPAG"))
        vpSec0531HPAGAdd = IIf(GetDrValue(pDrAuthority, "x0531HPAGADD") = "", False, GetDrValue(pDrAuthority, "x0531HPAGADD"))
        vpSec0531HPAGEdit = IIf(GetDrValue(pDrAuthority, "x0531HPAGEDIT") = "", False, GetDrValue(pDrAuthority, "x0531HPAGEDIT"))
        vpSec0531HPAGDelete = IIf(GetDrValue(pDrAuthority, "x0531HPAGDELETE") = "", False, GetDrValue(pDrAuthority, "x0531HPAGDELETE"))
        vpSec0531OTHERS = IIf(GetDrValue(pDrAuthority, "x0531OTHERS") = "", False, GetDrValue(pDrAuthority, "x0531OTHERS"))
        vpSec0531OTHERSAdd = IIf(GetDrValue(pDrAuthority, "x0531OTHERSADD") = "", False, GetDrValue(pDrAuthority, "x0531OTHERSADD"))
        vpSec0531OTHERSEdit = IIf(GetDrValue(pDrAuthority, "x0531OTHERSEDIT") = "", False, GetDrValue(pDrAuthority, "x0531OTHERSEDIT"))
        vpSec0531OTHERSDelete = IIf(GetDrValue(pDrAuthority, "x0531OTHERSDELETE") = "", False, GetDrValue(pDrAuthority, "x0531OTHERSDELETE"))

        'ZWHEELS SETUP
        vpSec0532 = IIf(GetDrValue(pDrAuthority, "x0532") = "", False, GetDrValue(pDrAuthority, "x0532"))


        'ZWHEELS SETUP
        vpSec0533Add = IIf(GetDrValue(pDrAuthority, "x0533Add") = "", False, GetDrValue(pDrAuthority, "x0533Add"))
        vpSec0533Delete = IIf(GetDrValue(pDrAuthority, "x0533Delete") = "", False, GetDrValue(pDrAuthority, "x0533Delete"))
        vpSec0533Edit = IIf(GetDrValue(pDrAuthority, "x0533Edit") = "", False, GetDrValue(pDrAuthority, "x0533Edit"))
        vpSec0533 = IIf(GetDrValue(pDrAuthority, "x0533") = "", False, GetDrValue(pDrAuthority, "x0533"))

        'ZWHEELS ML SETUP
        vpSec0534 = IIf(GetDrValue(pDrAuthority, "x0534") = "", False, GetDrValue(pDrAuthority, "x0534"))
        vpSec0534Insert = IIf(GetDrValue(pDrAuthority, "x0534Insert") = "", False, GetDrValue(pDrAuthority, "x0534Insert"))
        vpSec0534Edit = IIf(GetDrValue(pDrAuthority, "x0534Edit") = "", False, GetDrValue(pDrAuthority, "x0534Edit"))
        vpSec0534Delete = IIf(GetDrValue(pDrAuthority, "x0534Delete") = "", False, GetDrValue(pDrAuthority, "x0534Delete"))
        vpSec0534Print = IIf(GetDrValue(pDrAuthority, "x0534Print") = "", False, GetDrValue(pDrAuthority, "x0534Print"))
        vpSec0534NormalLedger = IIf(GetDrValue(pDrAuthority, "x0534NormalLedger") = "", False, GetDrValue(pDrAuthority, "x0534NormalLedger"))
        vpSec0534StockCard = IIf(GetDrValue(pDrAuthority, "x0534StockCard") = "", False, GetDrValue(pDrAuthority, "x0534StockCard"))
        vpSec0534CouponStyle = IIf(GetDrValue(pDrAuthority, "x0534CouponStyle") = "", False, GetDrValue(pDrAuthority, "x0534CouponStyle"))
        vpSec0534MLLedger = IIf(GetDrValue(pDrAuthority, "x0534MLLedger") = "", False, GetDrValue(pDrAuthority, "x0534MLLedger"))
        vpSec0534MLRelatedForms = IIf(GetDrValue(pDrAuthority, "x0534MLRelatedForms") = "", False, GetDrValue(pDrAuthority, "x0534MLRelatedForms"))
        vpSec0534ChSt = IIf(GetDrValue(pDrAuthority, "x0534ChSt") = "", False, GetDrValue(pDrAuthority, "x0534ChSt"))
        vpSec0534PayType = IIf(GetDrValue(pDrAuthority, "x0534PayType") = "", False, GetDrValue(pDrAuthority, "x0534PayType"))
        vpSec0534PromiseDate = IIf(GetDrValue(pDrAuthority, "x0534PromiseDate") = "", False, GetDrValue(pDrAuthority, "x0534PromiseDate"))
        vpSec0534ERemark = IIf(GetDrValue(pDrAuthority, "x0534ERemark") = "", False, GetDrValue(pDrAuthority, "x0534ERemark"))
        vpSec0534ENotes = IIf(GetDrValue(pDrAuthority, "x0534ENotes") = "", False, GetDrValue(pDrAuthority, "x0534ENotes"))
        vpSec0534CheckOS = IIf(GetDrValue(pDrAuthority, "x0534CheckOS") = "", False, GetDrValue(pDrAuthority, "x0534CheckOS"))
        vpSec0534CheckOSInst = IIf(GetDrValue(pDrAuthority, "x0534CheckOSInst") = "", False, GetDrValue(pDrAuthority, "x0534CheckOSInst"))
        vpSec0534CheckOSSett = IIf(GetDrValue(pDrAuthority, "x0534CheckOSSett") = "", False, GetDrValue(pDrAuthority, "x0534CheckOSSett"))
        vpSec0534F7Print = IIf(GetDrValue(pDrAuthority, "x0534F7Print") = "", False, GetDrValue(pDrAuthority, "x0534F7Print"))

        vpSec0536 = IIf(GetDrValue(pDrAuthority, "x0536") = "", False, GetDrValue(pDrAuthority, "x0536"))
        vpSec0537 = IIf(GetDrValue(pDrAuthority, "x0537") = "", False, GetDrValue(pDrAuthority, "x0537"))
        vpSec0538 = IIf(GetDrValue(pDrAuthority, "x0538") = "", False, GetDrValue(pDrAuthority, "x0538"))
        vpSec0539 = IIf(GetDrValue(pDrAuthority, "x0539") = "", False, GetDrValue(pDrAuthority, "x0539"))

    End Sub

    Private Sub GroupAuthority_Retrieve8(ByVal pDrAuthority As SqlDataReader)

        '01 Z-SETUP
        ' ===================
        vpSec0102 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0102"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0102"))))

        vpSec0103 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0103"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0103"))))
        vpSec0103Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0103Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0103Add"))))
        vpSec0103Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0103Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0103Edit"))))
        vpSec0103Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0103Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0103Delete"))))

        vpSec0104 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0104"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0104"))))
        vpSec0104Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0104Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0104Add"))))
        vpSec0104Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0104Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0104Edit"))))
        vpSec0104Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0104Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0104Delete"))))

        vpSec0105 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0105"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0105"))))
        vpSec0105Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0105Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0105Add"))))
        vpSec0105Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0105Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0105Edit"))))
        vpSec0105Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0105Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0105Delete"))))

        vpSec0106 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0106"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0106"))))
        vpSec0106Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0106Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0106Add"))))
        vpSec0106Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0106Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0106Edit"))))
        vpSec0106Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0106Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0106Delete"))))

        vpSec0107 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0107"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0107"))))
        vpSec0107Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0107Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0107Add"))))
        vpSec0107Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0107Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0107Edit"))))
        vpSec0107Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0107Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0107Delete"))))

        vpSec0108 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0108"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0108"))))
        vpSec0108Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0108Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0108Add"))))
        vpSec0108Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0108Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0108Edit"))))
        vpSec0108Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0108Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0108Delete"))))

        vpSec0109 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0109"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0109"))))
        vpSec0109Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0109Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0109Add"))))
        vpSec0109Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0109Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0109Edit"))))
        vpSec0109Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0109Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0109Delete"))))

        vpSec0110 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0110"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0110"))))
        vpSec0110Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0110Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0110Add"))))
        vpSec0110Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0110Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0110Edit"))))
        vpSec0110Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0110Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0110Delete"))))

        vpSec0111 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0111"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0111"))))
        vpSec0111Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0111Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0111Add"))))
        vpSec0111Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0111Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0111Edit"))))
        vpSec0111Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0111Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0111Delete"))))

        vpSec0112 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0112"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0112"))))
        vpSec0112Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0112Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0112Add"))))
        vpSec0112Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0112Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0112Edit"))))
        vpSec0112Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0112Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0112Delete"))))

        vpSec0113 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0113"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0113"))))
        vpSec0113Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0113Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0113Add"))))
        vpSec0113Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0113Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0113Edit"))))
        vpSec0113Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0113Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0113Delete"))))

        vpSec0114 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0114"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0114"))))
        vpSec0114Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0114Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0114Add"))))
        vpSec0114Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0114Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0114Edit"))))
        vpSec0114Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0114Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0114Delete"))))

        vpSec0115 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0115"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0115"))))
        vpSec0115Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0115Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0115Add"))))
        vpSec0115Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0115Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0115Edit"))))
        vpSec0115Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0115Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0115Delete"))))

        vpSec0116 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0116"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0116"))))
        vpSec0116Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0116Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0116Add"))))
        vpSec0116Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0116Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0116Edit"))))
        vpSec0116Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0116Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0116Delete"))))

        vpSec0117 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0117"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0117"))))
        vpSec0117Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0117Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0117Add"))))
        vpSec0117Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0117Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0117Edit"))))
        vpSec0117Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0117Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0117Delete"))))

        vpSec0118 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0118"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0118"))))
        vpSec0118Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0118Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0118Add"))))
        vpSec0118Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0118Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0118Edit"))))
        vpSec0118Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0118Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0118Delete"))))

        vpSec0119 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0119"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0119"))))
        vpSec0119Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0119Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0119Add"))))
        vpSec0119Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0119Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0119Edit"))))
        vpSec0119Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0119Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0119Delete"))))

        vpSec0120 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0120"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0120"))))
        vpSec0120Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0120Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0120Add"))))
        vpSec0120Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0120Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0120Edit"))))
        vpSec0120Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0120Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0120Delete"))))

        vpSec0121 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0121"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0121"))))
        vpSec0121Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0121Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0121Add"))))
        vpSec0121Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0121Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0121Edit"))))
        vpSec0121Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0121Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0121Delete"))))

        vpSec0122 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0122"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0122"))))
        vpSec0122Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0122Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0122Add"))))
        vpSec0122Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0122Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0122Edit"))))
        vpSec0122Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0122Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0122Delete"))))

        vpSec0123 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0123"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0123"))))
        vpSec0123Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0123Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0123Add"))))
        vpSec0123Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0123Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0123Edit"))))
        vpSec0123Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0123Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0123Delete"))))

        vpSec0124 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0124"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0124"))))
        vpSec0124Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0124Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0124Add"))))
        vpSec0124Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0124Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0124Edit"))))
        vpSec0124Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0124Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0124Delete"))))

        vpSec0125 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0125"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0125"))))
        vpSec0125Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0125Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0125Add"))))
        vpSec0125Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0125Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0125Edit"))))
        vpSec0125Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0125Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0125Delete"))))

        vpSec0126 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0126"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0126"))))
        vpSec0126Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0126Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0126Add"))))
        vpSec0126Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0126Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0126Edit"))))
        vpSec0126Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0126Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0126Delete"))))

        vpSec0127 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0127"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0127"))))
        vpSec0127Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0127Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0127Add"))))
        vpSec0127Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0127Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0127Edit"))))
        vpSec0127Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0127Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0127Delete"))))

        vpSec0128 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0128"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0128"))))
        vpSec0128Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0128Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0128Add"))))
        vpSec0128Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0128Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0128Edit"))))
        vpSec0128Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0128Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0128Delete"))))

        vpSec0129 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0129"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0129"))))
        vpSec0129Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0129Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0129Add"))))
        vpSec0129Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0129Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0129Edit"))))
        vpSec0129Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0129Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0129Delete"))))

        vpSec0130 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0130"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0130"))))
        vpSec0130Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0130Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0130Add"))))
        vpSec0130Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0130Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0130Edit"))))
        vpSec0130Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0130Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0130Delete"))))

        '[/teckann] ST201309-000162
        vpSec0131Access = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0131Access"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0131Access"))))
        vpSec0131Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0131Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0131Add"))))
        vpSec0131Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0131Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0131Edit"))))
        vpSec0131Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0131Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0131Delete"))))
        '[teckann/]
        '02 ACCOUNT
        vpSec0206GroupBankIn = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206GroupBankIn"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206GroupBankIn"))))
        vpSec0605AssignVendor = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0605AssignVendor"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0605AssignVendor"))))
        vpSec0605ApplyDiscount = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0605ApplyDiscount"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0605ApplyDiscount"))))
        vpSec0212CopyAdd = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0212CopyAdd"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0212CopyAdd"))))

        vpSec0602EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x0602EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x0602EDocumentAccess"))
        vpSec0602EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x0602EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x0602EDocumentAdd"))
        vpSec0602EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x0602EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x0602EDocumentEdit"))
        vpSec0602EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x0602EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x0602EDocumentDelete"))
        vpSec0602EDocumentConfidential = IIf(GetDrValue(pDrAuthority, "x0602EDocumentConfidential") = "", False, GetDrValue(pDrAuthority, "x0602EDocumentConfidential"))

        vpSec0606EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x0606EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x0606EDocumentAccess"))
        vpSec0606EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x0606EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x0606EDocumentAdd"))
        vpSec0606EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x0606EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x0606EDocumentEdit"))
        vpSec0606EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x0606EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x0606EDocumentDelete"))
        vpSec0606EDocumentConfidential = IIf(GetDrValue(pDrAuthority, "x0606EDocumentConfidential") = "", False, GetDrValue(pDrAuthority, "x0606EDocumentConfidential"))

        vpSec0608EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x0608EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x0608EDocumentAccess"))
        vpSec0608EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x0608EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x0608EDocumentAdd"))
        vpSec0608EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x0608EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x0608EDocumentEdit"))
        vpSec0608EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x0608EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x0608EDocumentDelete"))
        vpSec0608EDocumentConfidential = IIf(GetDrValue(pDrAuthority, "x0608EDocumentConfidential") = "", False, GetDrValue(pDrAuthority, "x0608EDocumentConfidential"))

        '03-Z-CONTACTS
        '[CHRISTIAN] ST20130315 20130315
        vpSec0304GroupAuthority = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0304GroupAuthority"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0304GroupAuthority"))))
        '[/CHRISTIAN] ST20130315 20130315
        '[/CHENGWENKAI]ST201305-131 1037 27052013'
        vpSec0304HRSecurityLevel = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0304HRSecurityLevel"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0304HRSecurityLevel"))))
        '[CHENGWENKAI/]ST201305-131 1037 27052013'
        '[CHRISTIAN] 20130531 ST201305-000150
        vpSec0304HRViewSameLevel = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0304HRViewSameLevel"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0304HRViewSameLevel"))))
        '[/CHRISTIAN] 20130531 ST201305-000150

        vpSec0304EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x0304EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x0304EDocumentAccess"))
        vpSec0304EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x0304EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x0304EDocumentAdd"))
        vpSec0304EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x0304EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x0304EDocumentEdit"))
        vpSec0304EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x0304EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x0304EDocumentDelete"))
        vpSec0304EDocumentConfidential = IIf(GetDrValue(pDrAuthority, "x0304EDocumentConfidential") = "", False, GetDrValue(pDrAuthority, "x0304EDocumentConfidential"))

        '[/teckann] ST201309-000133 
        vpSec0307Access = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0307Access"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0307Access"))))
        vpSec0307Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0307Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0307Add"))))
        vpSec0307Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0307Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0307Edit"))))
        vpSec0307Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0307Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0307Delete"))))
        '[teckann/]
        vpSec0308Access = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0308Access"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0308Access"))))
        '06 Z-PROSPECT
        '[Jackson]st201401-000187
        vpSec0607 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0607"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0607"))))
        vpSec0802EventReAsign = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0802EventReAsign"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0802EventReAsign"))))

        vpSec0302ShowARBalance = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302ShowARBalance"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302ShowARBalance"))))
        vpSec0302ShowAPBalance = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302ShowAPBalance"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0302ShowAPBalance"))))
        vpSec0303ShowARBalance = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0303ShowARBalance"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0303ShowARBalance"))))
        vpSec0303ShowAPBalance = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0303ShowAPBalance"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0303ShowAPBalance"))))

        '13 Enquiry
        vpSec1302 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1302"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1302"))))
        vpSec1302EditEstColDate = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1302EditEstColDate"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1302EditEstColDate"))))

        'WORKSHOP-  
        vpSec1901ChSt = IIf(GetDrValue(pDrAuthority, "x1901chst") = "", False, GetDrValue(pDrAuthority, "x1901chst"))
        vpSec1901Reverse = IIf(GetDrValue(pDrAuthority, "x1901Reverse") = "", False, GetDrValue(pDrAuthority, "x1901Reverse"))
        vpSec1901Print = IIf(GetDrValue(pDrAuthority, "x1901Print") = "", False, GetDrValue(pDrAuthority, "x1901Print"))
        vpSec1901CheckIn = IIf(GetDrValue(pDrAuthority, "x1901CheckIn") = "", False, GetDrValue(pDrAuthority, "x1901CheckIn"))
        vpSec1901CompleteWO = IIf(GetDrValue(pDrAuthority, "x1901completeWO") = "", False, GetDrValue(pDrAuthority, "x1901completeWO"))
        vpSec1901ProfitLoss = IIf(GetDrValue(pDrAuthority, "x1901ProfitLoss") = "", False, GetDrValue(pDrAuthority, "x1901ProfitLoss"))
        vpSec1901ReGenerateBill = IIf(GetDrValue(pDrAuthority, "x1901ReGenerateBill") = "", False, GetDrValue(pDrAuthority, "x1901ReGenerateBill"))
        vpSec1901ExportCSV = IIf(GetDrValue(pDrAuthority, "x1901ExportCSV") = "", False, GetDrValue(pDrAuthority, "x1901ExportCSV"))
        vpSec1901GeneratePO = IIf(GetDrValue(pDrAuthority, "x1901GeneratePO") = "", False, GetDrValue(pDrAuthority, "x1901GeneratePO"))
        vpSec1902 = IIf(GetDrValue(pDrAuthority, "x1902") = "", False, GetDrValue(pDrAuthority, "x1902"))
        vpSec1902Add = IIf(GetDrValue(pDrAuthority, "x1902Add") = "", False, GetDrValue(pDrAuthority, "x1902Add"))
        vpSec1902Edit = IIf(GetDrValue(pDrAuthority, "x1902Edit") = "", False, GetDrValue(pDrAuthority, "x1902Edit"))
        vpSec1902Delete = IIf(GetDrValue(pDrAuthority, "x1902Delete") = "", False, GetDrValue(pDrAuthority, "x1902Delete"))
        vpSec1902ChSt = IIf(GetDrValue(pDrAuthority, "x1902ChSt") = "", False, GetDrValue(pDrAuthority, "x1902ChSt"))
        vpSec1903 = IIf(GetDrValue(pDrAuthority, "x1903") = "", False, GetDrValue(pDrAuthority, "x1903"))
        vpSec1903Add = IIf(GetDrValue(pDrAuthority, "x1903Add") = "", False, GetDrValue(pDrAuthority, "x1903Add"))
        vpSec1903Edit = IIf(GetDrValue(pDrAuthority, "x1903Edit") = "", False, GetDrValue(pDrAuthority, "x1903Edit"))
        vpSec1903Delete = IIf(GetDrValue(pDrAuthority, "x1903Delete") = "", False, GetDrValue(pDrAuthority, "x1903Delete"))
        vpSec1903ChSt = IIf(GetDrValue(pDrAuthority, "x1903ChSt") = "", False, GetDrValue(pDrAuthority, "x1903ChSt"))
        vpSec1903Update = IIf(GetDrValue(pDrAuthority, "x1903Update") = "", False, GetDrValue(pDrAuthority, "x1903Update"))
        vpSec1903Reverse = IIf(GetDrValue(pDrAuthority, "x1903Reverse") = "", False, GetDrValue(pDrAuthority, "x1903Reverse"))

        vpSec1904SCH = IIf(GetDrValue(pDrAuthority, "x1904SCH") = "", False, GetDrValue(pDrAuthority, "x1904SCH"))
        vpSec1904SCHAdd = IIf(GetDrValue(pDrAuthority, "x1904SCHAdd") = "", False, GetDrValue(pDrAuthority, "x1904SCHAdd"))
        vpSec1904SCHEdit = IIf(GetDrValue(pDrAuthority, "x1904SCHEdit") = "", False, GetDrValue(pDrAuthority, "x1904SCHEdit"))
        vpSec1904SCHDelete = IIf(GetDrValue(pDrAuthority, "x1904SCHDelete") = "", False, GetDrValue(pDrAuthority, "x1904SCHDelete"))
        vpSec1904SCHPrint = IIf(GetDrValue(pDrAuthority, "x1904SCHPrint") = "", False, GetDrValue(pDrAuthority, "x1904SCHPrint"))

        vpSec1906Add = IIf(GetDrValue(pDrAuthority, "x1906Add") = "", False, GetDrValue(pDrAuthority, "x1906Add"))
        vpSec1906Edit = IIf(GetDrValue(pDrAuthority, "x1906Edit") = "", False, GetDrValue(pDrAuthority, "x1906Edit"))
        vpSec1906Delete = IIf(GetDrValue(pDrAuthority, "x1906Delete") = "", False, GetDrValue(pDrAuthority, "x1906Delete"))

        vpSec1907 = IIf(GetDrValue(pDrAuthority, "x1907") = "", False, GetDrValue(pDrAuthority, "x1907"))
        vpSec1907Edit = IIf(GetDrValue(pDrAuthority, "x1907Edit") = "", False, GetDrValue(pDrAuthority, "x1907Edit"))
        vpSec1907Print = IIf(GetDrValue(pDrAuthority, "x1907Print") = "", False, GetDrValue(pDrAuthority, "x1907Print"))

        vpSec1913 = IIf(GetDrValue(pDrAuthority, "x1913") = "", False, GetDrValue(pDrAuthority, "x1913"))
        vpSec1913Add = IIf(GetDrValue(pDrAuthority, "x1913Add") = "", False, GetDrValue(pDrAuthority, "x1913Add"))
        vpSec1913Edit = IIf(GetDrValue(pDrAuthority, "x1913Edit") = "", False, GetDrValue(pDrAuthority, "x1913Edit"))
        vpSec1913Delete = IIf(GetDrValue(pDrAuthority, "x1913Delete") = "", False, GetDrValue(pDrAuthority, "x1913Delete"))

        vpSec1914 = IIf(GetDrValue(pDrAuthority, "x1914") = "", False, GetDrValue(pDrAuthority, "x1914"))
        vpSec1914Add = IIf(GetDrValue(pDrAuthority, "x1914Add") = "", False, GetDrValue(pDrAuthority, "x1914Add"))
        vpSec1914Edit = IIf(GetDrValue(pDrAuthority, "x1914Edit") = "", False, GetDrValue(pDrAuthority, "x1914Edit"))
        vpSec1914Delete = IIf(GetDrValue(pDrAuthority, "x1914Delete") = "", False, GetDrValue(pDrAuthority, "x1914Delete"))

        vpSec1915 = IIf(GetDrValue(pDrAuthority, "x1915") = "", False, GetDrValue(pDrAuthority, "x1915"))
        vpSec1915Add = IIf(GetDrValue(pDrAuthority, "x1915Add") = "", False, GetDrValue(pDrAuthority, "x1915Add"))
        vpSec1915Edit = IIf(GetDrValue(pDrAuthority, "x1915Edit") = "", False, GetDrValue(pDrAuthority, "x1915Edit"))
        vpSec1915Delete = IIf(GetDrValue(pDrAuthority, "x1915Delete") = "", False, GetDrValue(pDrAuthority, "x1915Delete"))
        vpSec1915Print = IIf(GetDrValue(pDrAuthority, "x1915Print") = "", False, GetDrValue(pDrAuthority, "x1915Print"))

        vpSec1916 = IIf(GetDrValue(pDrAuthority, "x1916") = "", False, GetDrValue(pDrAuthority, "x1916"))
        vpSec1916Add = IIf(GetDrValue(pDrAuthority, "x1916Add") = "", False, GetDrValue(pDrAuthority, "x1916Add"))
        vpSec1916Edit = IIf(GetDrValue(pDrAuthority, "x1916Edit") = "", False, GetDrValue(pDrAuthority, "x1916Edit"))
        vpSec1916Delete = IIf(GetDrValue(pDrAuthority, "x1916Delete") = "", False, GetDrValue(pDrAuthority, "x1916Delete"))

        vpSec1918 = IIf(GetDrValue(pDrAuthority, "x1918") = "", False, GetDrValue(pDrAuthority, "x1918"))

        vpSec1919 = IIf(GetDrValue(pDrAuthority, "x1919") = "", False, GetDrValue(pDrAuthority, "x1919"))
        vpSec1919Add = IIf(GetDrValue(pDrAuthority, "x1919Add") = "", False, GetDrValue(pDrAuthority, "x1919Add"))
        vpSec1919Edit = IIf(GetDrValue(pDrAuthority, "x1919Edit") = "", False, GetDrValue(pDrAuthority, "x1919Edit"))
        vpSec1919Delete = IIf(GetDrValue(pDrAuthority, "x1919Delete") = "", False, GetDrValue(pDrAuthority, "x1919Delete"))
        vpSec1919Convert = IIf(GetDrValue(pDrAuthority, "x1919Convert") = "", False, GetDrValue(pDrAuthority, "x1919Convert"))
        vpSec1919ImportExcel = IIf(GetDrValue(pDrAuthority, "x1919ImportExcel") = "", False, GetDrValue(pDrAuthority, "x1919ImportExcel"))
        '07-ZSYSTEM
        vpSec0704CopyAdd = IIf(GetDrValue(pDrAuthority, "x0704CopyAdd") = "", False, GetDrValue(pDrAuthority, "x0704CopyAdd"))

        vpSec0719 = IIf(GetDrValue(pDrAuthority, "x0719") = "", False, GetDrValue(pDrAuthority, "x0719"))
        vpSec0719Add = IIf(GetDrValue(pDrAuthority, "x0719Add") = "", False, GetDrValue(pDrAuthority, "x0719Add"))
        vpSec0719Edit = IIf(GetDrValue(pDrAuthority, "x0719Edit") = "", False, GetDrValue(pDrAuthority, "x0719Edit"))
        vpSec0719Delete = IIf(GetDrValue(pDrAuthority, "x0719Delete") = "", False, GetDrValue(pDrAuthority, "x0719Delete"))
        vpSec0719FilterAll = IIf(GetDrValue(pDrAuthority, "x0719FilterAll") = "", False, GetDrValue(pDrAuthority, "x0719FilterAll"))
        '[/CHRISTIAN] 20130423 ST201304-000127
        vpSec0702Doc = IIf(GetDrValue(pDrAuthority, "x0702Doc") = "", False, GetDrValue(pDrAuthority, "x0702Doc"))
        vpSec0702DocCopyAdd = IIf(GetDrValue(pDrAuthority, "x0702DocCopyAdd") = "", False, GetDrValue(pDrAuthority, "x0702DocCopyAdd"))

        vpSec0720 = IIf(GetDrValue(pDrAuthority, "x0720") = "", False, GetDrValue(pDrAuthority, "x0720"))

        vpSec0709 = IIf(GetDrValue(pDrAuthority, "x0709") = "", False, GetDrValue(pDrAuthority, "x0709"))
        vpSec0709Add = IIf(GetDrValue(pDrAuthority, "x0709Add") = "", False, GetDrValue(pDrAuthority, "x0709Add"))
        vpSec0709Edit = IIf(GetDrValue(pDrAuthority, "x0709Edit") = "", False, GetDrValue(pDrAuthority, "x0709Edit"))
        vpSec0709Delete = IIf(GetDrValue(pDrAuthority, "x0709Delete") = "", False, GetDrValue(pDrAuthority, "x0709Delete"))
        vpSec0709ChSt = IIf(GetDrValue(pDrAuthority, "x0709ChSt") = "", False, GetDrValue(pDrAuthority, "x0709ChSt"))
        vpSec0709Start = IIf(GetDrValue(pDrAuthority, "x0709Start") = "", False, GetDrValue(pDrAuthority, "x0709Start"))

        vpSec0703UploadTablet = IIf(GetDrValue(pDrAuthority, "x0703UploadTablet") = "", False, GetDrValue(pDrAuthority, "x0703UploadTablet"))
        vpSec0703UploadWebEnquiry = IIf(GetDrValue(pDrAuthority, "x0703UploadWebEnquiry") = "", False, GetDrValue(pDrAuthority, "x0703UploadWebEnquiry"))

        vpSec0710 = IIf(GetDrValue(pDrAuthority, "x0710") = "", False, GetDrValue(pDrAuthority, "x0710"))
        vpSec0710Add = IIf(GetDrValue(pDrAuthority, "x0710Add") = "", False, GetDrValue(pDrAuthority, "x0710Add"))
        vpSec0710Edit = IIf(GetDrValue(pDrAuthority, "x0710Edit") = "", False, GetDrValue(pDrAuthority, "x0710Edit"))
        vpSec0710Delete = IIf(GetDrValue(pDrAuthority, "x0710Delete") = "", False, GetDrValue(pDrAuthority, "x0710Delete"))
        vpSec0717 = IIf(GetDrValue(pDrAuthority, "x0717") = "", False, GetDrValue(pDrAuthority, "x0717"))

        vpSec0711 = IIf(GetDrValue(pDrAuthority, "x0711") = "", False, GetDrValue(pDrAuthority, "x0711"))
        vpSec0711Add = IIf(GetDrValue(pDrAuthority, "x0711Add") = "", False, GetDrValue(pDrAuthority, "x0711Add"))
        vpSec0711Edit = IIf(GetDrValue(pDrAuthority, "x0711Edit") = "", False, GetDrValue(pDrAuthority, "x0711Edit"))
        vpSec0711ChSt = IIf(GetDrValue(pDrAuthority, "x0711ChSt") = "", False, GetDrValue(pDrAuthority, "x0711ChSt"))
        vpSec0711Process = IIf(GetDrValue(pDrAuthority, "x0711Process") = "", False, GetDrValue(pDrAuthority, "x0711Process"))

        vpSec0712 = IIf(GetDrValue(pDrAuthority, "x0712") = "", False, GetDrValue(pDrAuthority, "x0712"))
        '[CHRISTIAN/] 20130423 201304-000127

        '08-ZLAW
        vpSec0802Insert = IIf(GetDrValue(pDrAuthority, "x0802Insert") = "", False, GetDrValue(pDrAuthority, "x0802Insert"))
        vpSec0802Print = IIf(GetDrValue(pDrAuthority, "x0802Print") = "", False, GetDrValue(pDrAuthority, "x0802Print"))
        vpSec0802Conveyance = IIf(GetDrValue(pDrAuthority, "x0802Conveyance") = "", False, GetDrValue(pDrAuthority, "x0802Conveyance"))
        vpSec0802AccSum = IIf(GetDrValue(pDrAuthority, "x0802AccSum") = "", False, GetDrValue(pDrAuthority, "x0802AccSum"))
        vpSec0802Mail = IIf(GetDrValue(pDrAuthority, "x0802Mail") = "", False, GetDrValue(pDrAuthority, "x0802Mail"))
        vpSec0802Form = IIf(GetDrValue(pDrAuthority, "x0802Form") = "", False, GetDrValue(pDrAuthority, "x0802Form"))
        vpSec0802ProFee = IIf(GetDrValue(pDrAuthority, "x0802ProFee") = "", False, GetDrValue(pDrAuthority, "x0802ProFee"))
        vpSec0802DisbGen = IIf(GetDrValue(pDrAuthority, "x0802DisbGen") = "", False, GetDrValue(pDrAuthority, "x0802DisbGen"))
        vpSec0802SubAdd = IIf(GetDrValue(pDrAuthority, "x0802SubAdd") = "", False, GetDrValue(pDrAuthority, "x0802SubAdd"))
        vpSec0802SubEdit = IIf(GetDrValue(pDrAuthority, "x0802SubEdit") = "", False, GetDrValue(pDrAuthority, "x0802SubEdit"))
        vpSec0802RoleImport = IIf(GetDrValue(pDrAuthority, "x0802RoleImport") = "", False, GetDrValue(pDrAuthority, "x0802RoleImport"))
        vpSec0802DirDisbAdd = IIf(GetDrValue(pDrAuthority, "x0802DirDisbAdd") = "", False, GetDrValue(pDrAuthority, "x0802DirDisbAdd"))
        vpSec0802DirDisbEdit = IIf(GetDrValue(pDrAuthority, "x0802DirDisbEdit") = "", False, GetDrValue(pDrAuthority, "x0802DirDisbEdit"))
        vpSec0802DirDisbCopyAdd = IIf(GetDrValue(pDrAuthority, "x0802DirDisbCopyAdd") = "", False, GetDrValue(pDrAuthority, "x0802DirDisbCopyAdd"))

        '33 I-EATS
        vpSec3301 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3301"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3301"))))
        vpSec3302 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302"))))
        vpSec3302Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302Add"))))
        vpSec3302Insert = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302Insert"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302Insert"))))
        vpSec3302CopyAdd = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302CopyAdd"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302CopyAdd"))))
        vpSec3302Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302Edit"))))
        vpSec3302Print = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302Print"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302Print"))))
        vpSec3302ChSt = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302ChSt"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302ChSt"))))
        vpSec3302Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302Update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302Update"))))
        vpSec3302Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302Reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302Reverse"))))
        vpSec3302PostKitchen = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302PostKitchen"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302PostKitchen"))))
        vpSec3302UnPostKitchen = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302UnPostKitchen"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302UnPostKitchen"))))
        vpSec3302PostAccount = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302PostAccount"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302PostAccount"))))
        vpSec3302UnPostAccount = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302UnPostAccount"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302UnPostAccount"))))

        vpSec3302ChangeInvoiceDate = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302ChangeInvoiceDate"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302ChangeInvoiceDate"))))
        vpSec3302ChangeDeliveryDateTime = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302ChangeDeliveryDateTime"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302ChangeDeliveryDateTime"))))

        vpSec3302DownloadWeb = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302DownloadWeb"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302DownloadWeb"))))
        vpSec3302EditMainSo = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302EditMainSo"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302EditMainSo"))))
        vpSec3302ViewAll = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302ViewAll"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302ViewAll"))))
        vpSec3303AssignChef = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3303AssignChef"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3303AssignChef"))))
        vpSec3305Pack = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3305Pack"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3305Pack"))))

        vpSec3306AssignVeh = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3306AssignVeh"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3306AssignVeh"))))

        vpSec3307Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3307Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3307Add"))))
        vpSec3307Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3307Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3307Edit"))))
        vpSec3307Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3307Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3307Delete"))))
        vpSec3307CopyAdd = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3307CopyAdd"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3307CopyAdd"))))
        vpSec3307PostToWeb = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3307PostToWeb"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3307PostToWeb"))))
        vpSec3307RefreshWeb = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3307RefreshWeb"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3307RefreshWeb"))))

        vpSec3303 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3303"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3303"))))
        vpSec3304 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3304"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3304"))))
        vpSec3305 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3305"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3305"))))
        vpSec3306 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3306"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3306"))))
        vpSec3307 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3307"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3307"))))
        vpSec3308 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3308"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3308"))))

        vpSec3309Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3309Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3309Add"))))
        vpSec3309Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3309Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3309Edit"))))
        vpSec3309CopyAdd = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3309CopyAdd"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3309CopyAdd"))))
        vpSec3309Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3309Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3309Delete"))))
        vpSec3309ChSt = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3309ChSt"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3309ChSt"))))
        vpSec3309Revise = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3309Revise"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3309Revise"))))
        vpSec3310 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3310"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3310"))))

        ' [leehk] 20150522 ST201505-000166 (Meal Supply Contract)
        vpSec3311Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3311Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3311Add"))))
        vpSec3311Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3311Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3311Edit"))))
        vpSec3311Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3311Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3311Delete"))))
        vpSec3311ChSt = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3311ChSt"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3311ChSt"))))
        vpSec3311Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3311Update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3311Update"))))
        vpSec3311Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3311Reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3311Reverse"))))
        vpSec3311Print = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3311Print"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3311Print"))))

        '[tengwei] 20190703 ST201906-000233 (Delivery Planning)
        vpSec3312Access = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3312Access"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3312Access"))))
        vpSec3312Unassign = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3312Unassign"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3312Unassign"))))
        vpSec3312Reorder = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3312Reorder"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3312Reorder"))))
        vpSec3312EditGrid = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3312EditGrid"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3312EditGrid"))))
        vpSec3312EditDate = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3312EditDate"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3312EditDate"))))
        vpSec3312Assgin = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3312Assign"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3312Assign"))))
        vpSec3312AddAcc = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3312AddAcc"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3312AddAcc"))))
        vpSec3312EditAcc = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3312EditAcc"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3312EditAcc"))))
        vpSec3312DltAcc = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3312DltAcc"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3312DltAcc"))))

        '11-ADMIN
        vpSec1102Print = IIf(GetDrValue(pDrAuthority, "x1102Print") = "", False, GetDrValue(pDrAuthority, "x1102Print"))
        vpSec1103Print = IIf(GetDrValue(pDrAuthority, "x1103Print") = "", False, GetDrValue(pDrAuthority, "x1103Print"))
        vpSec1105Print = IIf(GetDrValue(pDrAuthority, "x1105Print") = "", False, GetDrValue(pDrAuthority, "x1105Print"))
        ' 0307-Contra Master
        vpSec0307 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0307"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0307"))))
        '0214 Recuring Module  '[/jiancheng] 20130912 ST201309-010
        vpSec0214Access = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0214Access"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0214Access"))))
        vpSec0214Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0214Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0214Add"))))
        vpSec0214Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0214Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0214Edit"))))
        vpSec0214CopyAdd = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0214CopyAdd"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0214CopyAdd"))))
        vpSec0214Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0214Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0214Delete"))))
        vpSec0214ChSt = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0214ChSt"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0214ChSt"))))
        vpSec0214Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0214Update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0214Update"))))
        vpSec0214Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0214Reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0214Reverse"))))
        vpSec0214Process = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0214Process"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0214Process"))))
        vpSec0214EditNextProcessDate = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0214EditNextProcessDate"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0214EditNextProcessDate"))))
        vpSec0214ViewHistory = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0214ViewHistory"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0214ViewHistory"))))

        'js
        vpSec0206EditBank = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206EditBank"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0206EditBank"))))
        vpSec0205EditBank = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205EditBank"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205EditBank"))))
        vpSec0205ViewAll = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205ViewAll"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205ViewAll"))))

        '[jiancheng/] 20130912 ST201309-010
        ' 0205 - VIEW BANK BALANCE
        vpSec0205ViewBankBal = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205ViewBankBal"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205ViewBankBal"))))
        '[/jiancheng] 20131030 ST201310-149
        vpSec0205ChangeChequeNo = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205ChangeCheNo"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205ChangeCheNo"))))
        '[jiancheng/] 20131030 ST201310-149
        vpSec0205PrintOpen = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205PrintOpen"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0205PrintOpen"))))
        '0207 Sales  '[/jiancheng] 20130913 ST201309-105
        vpSec0207ConsoldtAdd = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207ConsoldtAdd"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207ConsoldtAdd"))))
        vpSec0207AddSubConsoldt = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207AddSubConsoldt"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207AddSubConsoldt"))))
        '[jiancheng/] 20130913 ST201309-105
        vpSec0207ConvertConsldtInv = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207ConvertConsldtInv"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207ConvertConsldtInv"))))

        vpSec0207Preview = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Preview"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207Preview"))))
        vpSec0207PrtBatchPrinting = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207PrtBatchPrinting"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207PrtBatchPrinting"))))

        vpSec0207ByPassCreditLimit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207ByPassCreditLimit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207ByPassCreditLimit"))))
        vpSec0207ByPassAging = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207ByPassAging"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207ByPassAging"))))
        vpSec0207ViewAllBranch = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207ViewAllBranch"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0207ViewAllBranch"))))
        ' 0209 - COA
        vpSec0209ChangeLedger = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0209ChangeLedger"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0209ChangeLedger"))))
        '0218
        vpSec0218Review = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0218Review"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0218Review"))))
        vpSec0218Approve = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0218Approve"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0218Approve"))))
        vpSec0218ViewAll = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0218ViewAll"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0218ViewAll"))))
        vpSec0218ImportSO = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0218ImportSO"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0218ImportSO"))))
        '0227
        vpSec0227Review = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0227Review"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0227Review"))))
        vpSec0227Approve = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0227Approve"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0227Approve"))))
        vpSec0227ViewAll = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0227ViewAll"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0227ViewAll"))))


        '-STOCK
        vpSec1401POTAB = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401POTAB"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401POTAB"))))
        vpSec1401VITAB = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401VITAB"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401VITAB"))))
        vpSec1401INVTAB = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401INVTAB"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401INVTAB"))))
        vpSec1401ALLTAB = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401ALLTAB"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401ALLTAB"))))
        vpSec1401GRNTAB = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401GRNTAB"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401GRNTAB"))))
        vpSec1401SOTAB = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401SOTAB"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401SOTAB"))))
        vpSec1401StockDetail = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401StockDetail"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401StockDetail"))))
        vpSec1431Access = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1431Access"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1431Access"))))
        vpSec1431AccessByValue = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1431AccessByValue"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1431AccessByValue"))))
        vpSec1431AccessMaxMin = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1431AccessMaxMin"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1431AccessMaxMin"))))
        vpSec1433 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1433"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1433"))))
        vpSec1432Access = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1432Access"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1432Access"))))
        vpSec1432Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1432Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1432Add"))))
        vpSec1432Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1432edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1432edit"))))
        vpSec1432Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1432delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1432delete"))))
        vpSec1402ViewAllBranchDocs = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1402ViewAllBranchDocs"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1402ViewAllBranchDocs"))))
        vpSec1415ViewAllBranchDocs = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1415ViewAllBranchDocs"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1415ViewAllBranchDocs"))))
        vpSec1401BuyingPrice = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401BuyingPrice"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1401BuyingPrice"))))

        'COURSE
        vpSec3101 = IIf(GetDrValue(pDrAuthority, "x3101") = "", False, GetDrValue(pDrAuthority, "x3101"))

        vpSec3102 = IIf(GetDrValue(pDrAuthority, "x3102") = "", False, GetDrValue(pDrAuthority, "x3102"))
        vpSec3102Add = IIf(GetDrValue(pDrAuthority, "x3102Add") = "", False, GetDrValue(pDrAuthority, "x3102Add"))
        vpSec3102Edit = IIf(GetDrValue(pDrAuthority, "x3102Edit") = "", False, GetDrValue(pDrAuthority, "x3102Edit"))
        vpSec3102Delete = IIf(GetDrValue(pDrAuthority, "x3102Delete") = "", False, GetDrValue(pDrAuthority, "x3102Delete"))
        vpSec3102CHST = IIf(GetDrValue(pDrAuthority, "x3102CHST") = "", False, GetDrValue(pDrAuthority, "x3102CHST"))
        vpSec3102Print = IIf(GetDrValue(pDrAuthority, "x3102Print") = "", False, GetDrValue(pDrAuthority, "x3102Print"))
        vpSec3102Update = IIf(GetDrValue(pDrAuthority, "x3102Update") = "", False, GetDrValue(pDrAuthority, "x3102Update"))
        vpSec3102Reverse = IIf(GetDrValue(pDrAuthority, "x3102Reverse") = "", False, GetDrValue(pDrAuthority, "x3102Reverse"))

        vpSec3103 = IIf(GetDrValue(pDrAuthority, "x3103") = "", False, GetDrValue(pDrAuthority, "x3103"))
        vpSec3103Add = IIf(GetDrValue(pDrAuthority, "x3103Add") = "", False, GetDrValue(pDrAuthority, "x3103Add"))
        vpSec3103Edit = IIf(GetDrValue(pDrAuthority, "x3103Edit") = "", False, GetDrValue(pDrAuthority, "x3103Edit"))
        vpSec3103Delete = IIf(GetDrValue(pDrAuthority, "x3103Delete") = "", False, GetDrValue(pDrAuthority, "x3103Delete"))
        vpSec3103CHST = IIf(GetDrValue(pDrAuthority, "x3103CHST") = "", False, GetDrValue(pDrAuthority, "x3103CHST"))
        vpSec3103Print = IIf(GetDrValue(pDrAuthority, "x3103Print") = "", False, GetDrValue(pDrAuthority, "x3103Print"))
        vpSec3103Update = IIf(GetDrValue(pDrAuthority, "x3103Update") = "", False, GetDrValue(pDrAuthority, "x3103Update"))
        vpSec3103Reverse = IIf(GetDrValue(pDrAuthority, "x3103Reverse") = "", False, GetDrValue(pDrAuthority, "x3103Reverse"))

        vpSec3104 = IIf(GetDrValue(pDrAuthority, "x3104") = "", False, GetDrValue(pDrAuthority, "x3104"))
        vpSec3104Add = IIf(GetDrValue(pDrAuthority, "x3104Add") = "", False, GetDrValue(pDrAuthority, "x3104Add"))
        vpSec3104Edit = IIf(GetDrValue(pDrAuthority, "x3104Edit") = "", False, GetDrValue(pDrAuthority, "x3104Edit"))
        vpSec3104Delete = IIf(GetDrValue(pDrAuthority, "x3104Delete") = "", False, GetDrValue(pDrAuthority, "x3104Delete"))
        vpSec3104CHST = IIf(GetDrValue(pDrAuthority, "x3104CHST") = "", False, GetDrValue(pDrAuthority, "x3104CHST"))
        vpSec3104Print = IIf(GetDrValue(pDrAuthority, "x3104Print") = "", False, GetDrValue(pDrAuthority, "x3104Print"))
        vpSec3104Update = IIf(GetDrValue(pDrAuthority, "x3104Update") = "", False, GetDrValue(pDrAuthority, "x3104Update"))
        vpSec3104Reverse = IIf(GetDrValue(pDrAuthority, "x3104Reverse") = "", False, GetDrValue(pDrAuthority, "x3104Reverse"))

        vpSec3105 = IIf(GetDrValue(pDrAuthority, "x3105") = "", False, GetDrValue(pDrAuthority, "x3105"))
        vpSec3105Add = IIf(GetDrValue(pDrAuthority, "x3105Add") = "", False, GetDrValue(pDrAuthority, "x3105Add"))
        vpSec3105Edit = IIf(GetDrValue(pDrAuthority, "x3105Edit") = "", False, GetDrValue(pDrAuthority, "x3105Edit"))
        vpSec3105Delete = IIf(GetDrValue(pDrAuthority, "x3105Delete") = "", False, GetDrValue(pDrAuthority, "x3105Delete"))
        vpSec3105CHST = IIf(GetDrValue(pDrAuthority, "x3105CHST") = "", False, GetDrValue(pDrAuthority, "x3105CHST"))
        vpSec3105Print = IIf(GetDrValue(pDrAuthority, "x3105Print") = "", False, GetDrValue(pDrAuthority, "x3105Print"))
        vpSec3105Update = IIf(GetDrValue(pDrAuthority, "x3105Update") = "", False, GetDrValue(pDrAuthority, "x3105Update"))
        vpSec3105Reverse = IIf(GetDrValue(pDrAuthority, "x3105Reverse") = "", False, GetDrValue(pDrAuthority, "x3105Reverse"))

        vpSec3106 = IIf(GetDrValue(pDrAuthority, "x3106") = "", False, GetDrValue(pDrAuthority, "x3106"))
        vpSec3106Add = IIf(GetDrValue(pDrAuthority, "x3106Add") = "", False, GetDrValue(pDrAuthority, "x3106Add"))
        vpSec3106Edit = IIf(GetDrValue(pDrAuthority, "x3106Edit") = "", False, GetDrValue(pDrAuthority, "x3106Edit"))
        vpSec3106Delete = IIf(GetDrValue(pDrAuthority, "x3106Delete") = "", False, GetDrValue(pDrAuthority, "x3106Delete"))

        vpSec3107 = IIf(GetDrValue(pDrAuthority, "x3107") = "", False, GetDrValue(pDrAuthority, "x3107"))
        vpSec3107Add = IIf(GetDrValue(pDrAuthority, "x3107Add") = "", False, GetDrValue(pDrAuthority, "x3107Add"))
        vpSec3107Edit = IIf(GetDrValue(pDrAuthority, "x3107Edit") = "", False, GetDrValue(pDrAuthority, "x3107Edit"))
        vpSec3107Delete = IIf(GetDrValue(pDrAuthority, "x3107Delete") = "", False, GetDrValue(pDrAuthority, "x3107Delete"))

        ' 17 Z-HR
        ' ========
        vpSec1701ViewAll = IIf(GetDrValue(pDrAuthority, "x1701ViewAll") = "", False, GetDrValue(pDrAuthority, "x1701ViewAll"))
        vpSec1715ViewAll = IIf(GetDrValue(pDrAuthority, "x1715ViewAll") = "", False, GetDrValue(pDrAuthority, "x1715ViewAll"))
        '[/teckann] ST201308-000075 
        vpSec1703Security = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1703Security"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1703Security"))))
        vpSec1703EmployeeDet = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1703EmployeeDet"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1703EmployeeDet"))))

        vpSec1703HRSecurityLevel = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1703HRSecurityLevel"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1703HRSecurityLevel"))))
        '[teckann/]

        vpSec1715Print = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1715Print"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1715Print"))))

        '[/teckann] ST201309-000133 
        vpSec1718Access = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1718Access"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1718Access"))))
        vpSec1718Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1718Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1718Add"))))
        vpSec1718Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1718Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1718Edit"))))
        vpSec1718Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1718Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1718Delete"))))

        vpSec1719Access = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1719Access"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1719Access"))))
        vpSec1719Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1719Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1719Add"))))
        vpSec1719Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1719Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1719Edit"))))
        vpSec1719Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1719Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1719Delete"))))

        vpSec1720Access = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1720Access"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1720Access"))))
        vpSec1720Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1720Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1720Add"))))
        vpSec1720Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1720Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1720Edit"))))
        vpSec1720Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1720Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1720Delete"))))

        vpSec1721Access = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1721Access"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1721Access"))))
        vpSec1721Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1721Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1721Add"))))
        vpSec1721Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1721Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1721Edit"))))
        vpSec1721Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1721Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1721Delete"))))

        ' 18 Z-POS
        ' ========
        vpSec1822 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1822"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1822"))))
        vpSec1822Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1822Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1822Add"))))
        vpSec1822Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1822Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1822Edit"))))
        vpSec1822ChSt = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1822ChSt"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1822ChSt"))))
        vpSec1822Generate = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1822Generate"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1822Generate"))))

        vpSec2418 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2418"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2418"))))
        vpSec2418Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2418Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2418Add"))))
        vpSec2418Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2418Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2418Edit"))))
        vpSec2418Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2418Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2418Delete"))))
        vpSec2419 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2419"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2419"))))
        vpSec2419Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2419Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2419Add"))))
        vpSec2419Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2419Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2419Edit"))))
        vpSec2419Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2419Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2419Delete"))))
        vpSec0608 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0608"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0608"))))
        vpSec0608Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0608add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0608add"))))
        vpSec0608Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0608edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0608edit"))))
        vpSec0608Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0608delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0608delete"))))
        vpSec2420 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2420"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2420"))))
        vpSec2420Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2420add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2420add"))))
        vpSec2420Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2420edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2420edit"))))
        vpSec2420Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2420delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2420delete"))))
        vpSec1724 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1724"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1724"))))
        vpSec1724Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1724add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1724add"))))
        vpSec1724Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1724edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1724edit"))))
        vpSec1724Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1724delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1724delete"))))
        vpSec2421 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2421"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2421"))))
        vpSec2421Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2421add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2421add"))))
        vpSec2421Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2421edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2421edit"))))
        vpSec2421Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2421delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2421delete"))))
        vpSec2422 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2422"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2422"))))
        vpSec2422Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2422add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2422add"))))
        vpSec2422Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2422edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2422edit"))))
        vpSec2422Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2422delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2422delete"))))
        vpSec2423 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2423"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2423"))))
        vpSec0908 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0908"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0908"))))
        vpSec0908Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0908add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0908add"))))
        vpSec0908Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0908edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0908edit"))))
        vpSec0908Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0908delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0908delete"))))
        vpSec2424 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2424"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2424"))))

        vpSec2425 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2425"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2425"))))
        vpSec2425Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2425Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2425Add"))))
        vpSec2425Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2425Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2425Edit"))))
        vpSec2425DetailModify = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2425DetailModify"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2425DetailModify"))))
        vpSec2425ChSt = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2425ChSt"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2425ChSt"))))
        vpSec2426 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2426"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2426"))))
        vpSec2428 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2428"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2428"))))
        vpSec2429 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2429"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2429"))))
        vpSec24DueDateMonitoring = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x24DueDateMonitoring"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x24DueDateMonitoring"))))
        vpSec24EventMonitoring = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x24EventMonitoring"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x24EventMonitoring"))))
        vpSec24ContractGroupEnquiry = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x24ContractGroupEnquiry"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x24ContractGroupEnquiry"))))

        vpSec2427JobOrder = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2427JobOrder"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2427JobOrder"))))
        vpSec2427Management = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2427Management"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2427Management"))))
        vpSec2427Others = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2427Others"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2427Others"))))
        vpSec2427Revenue = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2427Revenue"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2427Revenue"))))
        vpSec2427Portfolio = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2427Portfolio"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2427Portfolio"))))
        vpSec2427ServiceContract = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2427ServiceContract"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2427ServiceContract"))))
        vpSec2427ServiceRecord = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2427ServiceRecord"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2427ServiceRecord"))))

        vpSec1722Access = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1722Access"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1722Access"))))
        vpSec1722Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1722Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1722Add"))))
        vpSec1722Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1722Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1722Edit"))))
        vpSec1722Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1722Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1722Delete"))))
        '[teckann/]

        '[/teckann] ST201309-000162
        vpSec1723Access = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1723Access"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1723Access"))))
        vpSec1723Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1723Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1723Add"))))
        vpSec1723Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1723Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1723Edit"))))
        vpSec1723Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1723Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1723Delete"))))
        '[teckann/]

        vpsec1727 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1727"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1727"))))
        vpsec1728 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1728"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1728"))))
        vpsec1729 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1729"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1729"))))
        vpsec1730 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1730"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1730"))))
        vpsec1731 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1731"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1731"))))
        vpsec1732 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1732"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1732"))))
        vpsec1733 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1733"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1733"))))



        vpSec1724EDocumentAccess = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1724EDocumentAccess"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1724EDocumentAccess"))))
        vpSec1724EDocumentAdd = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1724EDocumentAdd"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1724EDocumentAdd"))))
        vpSec1724EDocumentEdit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1724EDocumentEdit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1724EDocumentEdit"))))
        vpSec1724EDocumentDelete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1724EDocumentDelete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1724EDocumentDelete"))))
        vpSec1724EDocumentConfidential = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1724EDocumentConfidential"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1724EDocumentConfidential"))))

        vpSec1725Access = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1725Access"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1725Access"))))
        vpSec1725Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1725Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1725Add"))))
        vpSec1725Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1725Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1725Edit"))))
        vpSec1725Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1725Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1725Delete"))))

        vpSec1725EDocumentAccess = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1725EDocumentAccess"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1725EDocumentAccess"))))
        vpSec1725EDocumentAdd = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1725EDocumentAdd"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1725EDocumentAdd"))))
        vpSec1725EDocumentEdit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1725EDocumentEdit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1725EDocumentEdit"))))
        vpSec1725EDocumentDelete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1725EDocumentDelete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1725EDocumentDelete"))))
        vpSec1725EDocumentConfidential = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1725EDocumentConfidential"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1725EDocumentConfidential"))))

        vpSec1726Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1726Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1726Add"))))
        vpSec1726Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1726Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1726Edit"))))
        vpSec1726Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1726Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1726Delete"))))

        vpSec1726EDocumentAccess = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1726EDocumentAccess"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1726EDocumentAccess"))))
        vpSec1726EDocumentAdd = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1726EDocumentAdd"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1726EDocumentAdd"))))
        vpSec1726EDocumentEdit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1726EDocumentEdit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1726EDocumentEdit"))))
        vpSec1726EDocumentDelete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1726EDocumentDelete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1726EDocumentDelete"))))
        vpSec1726EDocumentConfidential = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1726EDocumentConfidential"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1726EDocumentConfidential"))))

        vpSec1701EDocumentAccess = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1701EDocumentAccess"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1701EDocumentAccess"))))
        vpSec1701EDocumentAdd = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1701EDocumentAdd"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1701EDocumentAdd"))))
        vpSec1701EDocumentEdit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1701EDocumentEdit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1701EDocumentEdit"))))
        vpSec1701EDocumentDelete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1701EDocumentDelete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1701EDocumentDelete"))))
        vpSec1701EDocumentConfidential = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1701EDocumentConfidential"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1701EDocumentConfidential"))))
        vpSec1701EFile = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1701EFile"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1701EFile"))))
        vpSec1701EUnFile = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1701EUnFile"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1701EUnFile"))))
        vpSec1701ESubmit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1701ESubmit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1701ESubmit"))))
        vpSec1701EUnSubmit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1701EUnSubmit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1701EUnSubmit"))))
        vpSec1701EditDeductDays = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1701EditDeductDays"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x1701EditDeductDays"))))

        ' 22 Z-PAYROLL
        ' =============
        vpSec2201ChSt = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201ChSt"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201ChSt"))))
        vpSec2222 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2222"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2222"))))
        vpSec2222Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2222add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2222add"))))
        vpSec2222Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2222edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2222edit"))))
        vpSec2222Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2222delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2222delete"))))
        vpSec2222ChSt = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2222chst"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2222chst"))))
        vpSec2222Update = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2222update"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2222update"))))
        vpSec2222Reverse = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2222reverse"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2222reverse"))))

        '[/teckann] ST201308-000075  
        vpSec2201Security = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201Security"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201Security"))))
        vpSec2201HRSecurityLevel = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201HRSecurityLevel"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2201HRSecurityLevel"))))
        '[teckann/]
        '[/jiancheng] 20130831 ST201308-175
        vpSec2206MassChangePC = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2206MassChangePC"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2206MassChangePC"))))
        vpSec2216MassChangePC = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2216MassChangePC"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2216MassChangePC"))))
        vpSec2218 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2218"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2218"))))
        vpSec2218Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2218Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2218Edit"))))
        vpSec2219 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2219"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2219"))))
        vpSec2219Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2219Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2219Edit"))))
        vpSec2219MassChangePC = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2219MassChangePC"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2219MassChangePC"))))
        '[jiancheng/] 20130831 ST201308-175

        vpSec2219Regen = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2219Regen"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2219Regen"))))

        ' 14 Z-ZSTOCK
        vpSec1401History = IIf(GetDrValue(pDrAuthority, "x1401History") = "", False, GetDrValue(pDrAuthority, "x1401History"))
        vpSec1401BKOrder = IIf(GetDrValue(pDrAuthority, "x1401BKOrder") = "", False, GetDrValue(pDrAuthority, "x1401BKOrder"))
        vpSec1401OnOrder = IIf(GetDrValue(pDrAuthority, "x1401OnOrder") = "", False, GetDrValue(pDrAuthority, "x1401OnOrder"))
        vpSec1401PlanOrder = IIf(GetDrValue(pDrAuthority, "x1401PlanOrder") = "", False, GetDrValue(pDrAuthority, "x1401PlanOrder"))
        vpSec1401ViewHideSupplier = IIf(GetDrValue(pDrAuthority, "x1401ViewHideSupplier") = "", False, GetDrValue(pDrAuthority, "x1401ViewHideSupplier"))
        vpSec1401EditImage = IIf(GetDrValue(pDrAuthority, "x1401EditImage") = "", False, GetDrValue(pDrAuthority, "x1401EditImage"))
        vpSec1401ViewSalesPrice = IIf(GetDrValue(pDrAuthority, "x1401ViewSalesPrice") = "", False, GetDrValue(pDrAuthority, "x1401ViewSalesPrice"))

        vpSec1401UniqueIDAccess = IIf(GetDrValue(pDrAuthority, "x1401UniqueIDAccess") = "", False, GetDrValue(pDrAuthority, "x1401UniqueIDAccess"))
        vpSec1401UniqueIDAdd = IIf(GetDrValue(pDrAuthority, "x1401UniqueIDAdd") = "", False, GetDrValue(pDrAuthority, "x1401UniqueIDAdd"))
        vpSec1401UniqueIDEdit = IIf(GetDrValue(pDrAuthority, "x1401UniqueIDEdit") = "", False, GetDrValue(pDrAuthority, "x1401UniqueIDEdit"))
        vpSec1401UniqueIDDelete = IIf(GetDrValue(pDrAuthority, "x1401UniqueIDDelete") = "", False, GetDrValue(pDrAuthority, "x1401UniqueIDDelete"))
        vpSec1401InitQty = IIf(GetDrValue(pDrAuthority, "x1401InitQty") = "", False, GetDrValue(pDrAuthority, "x1401InitQty"))

        '[/teckann] ST201309-000133 
        vpSec2220Access = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2220Access"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2220Access"))))
        vpSec2220Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2220Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2220Add"))))
        vpSec2220Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2220Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2220Edit"))))
        vpSec2220Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2220Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2220Delete"))))
        '[teckann/]
        vpSec2221Access = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2221Access"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2221Access"))))
        vpSec2221Add = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2221Add"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2221Add"))))
        vpSec2221Edit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2221Edit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2221Edit"))))
        vpSec2221Delete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2221Delete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2221Delete"))))
        vpSec2221Process = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2221Process"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2221Process"))))
        vpSec2221Lock = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2221Lock"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2221Lock"))))
        vpSec2221UnLock = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2221UnLock"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2221UnLock"))))

        ' ZACCOUNT
        vpSec0210Change = IIf(GetDrValue(pDrAuthority, "x0210Change") = "", False, GetDrValue(pDrAuthority, "x0210Change"))
        vpSec0228 = IIf(GetDrValue(pDrAuthority, "x0228") = "", False, GetDrValue(pDrAuthority, "x0228"))
        vpSec0229 = IIf(GetDrValue(pDrAuthority, "x0229") = "", False, GetDrValue(pDrAuthority, "x0229"))
        vpSec0230 = IIf(GetDrValue(pDrAuthority, "x0230") = "", False, GetDrValue(pDrAuthority, "x0230"))
        vpSec0202TransDelete = IIf(GetDrValue(pDrAuthority, "x0202TransDelete") = "", False, GetDrValue(pDrAuthority, "x0202TransDelete"))
        vpSec0202TransRecv = IIf(GetDrValue(pDrAuthority, "x0202TransRecv") = "", False, GetDrValue(pDrAuthority, "x0202TransRecv"))
        vpSec0202TransPayv = IIf(GetDrValue(pDrAuthority, "x0202TransPayv") = "", False, GetDrValue(pDrAuthority, "x0202TransPayv"))

        'ZASSET
        vpSec0906Print = IIf(GetDrValue(pDrAuthority, "x0906Print") = "", False, GetDrValue(pDrAuthority, "x0906Print"))
        vpSec0906AddJob = IIf(GetDrValue(pDrAuthority, "x0906AddJob") = "", False, GetDrValue(pDrAuthority, "x0906AddJob"))
        vpSec0906EditJob = IIf(GetDrValue(pDrAuthority, "x0906EditJob") = "", False, GetDrValue(pDrAuthority, "x0906EditJob"))
        vpSec0906DeleteJob = IIf(GetDrValue(pDrAuthority, "x0906DeleteJob") = "", False, GetDrValue(pDrAuthority, "x0906DeleteJob"))
        vpSec0906AddPart = IIf(GetDrValue(pDrAuthority, "x0906AddPart") = "", False, GetDrValue(pDrAuthority, "x0906AddPart"))
        vpSec0906EditPart = IIf(GetDrValue(pDrAuthority, "x0906EditPart") = "", False, GetDrValue(pDrAuthority, "x0906EditPart"))
        vpSec0906DeletePart = IIf(GetDrValue(pDrAuthority, "x0906DeletePart") = "", False, GetDrValue(pDrAuthority, "x0906DeletePart"))

        vpSec0903Print = IIf(GetDrValue(pDrAuthority, "x0903Print") = "", False, GetDrValue(pDrAuthority, "x0903Print"))

        vpSec0907 = IIf(GetDrValue(pDrAuthority, "x0907") = "", False, GetDrValue(pDrAuthority, "x0907"))
        vpSec0907Add = IIf(GetDrValue(pDrAuthority, "x0907Add") = "", False, GetDrValue(pDrAuthority, "x0907Add"))
        vpSec0907Edit = IIf(GetDrValue(pDrAuthority, "x0907Edit") = "", False, GetDrValue(pDrAuthority, "x0907Edit"))
        vpSec0907Delete = IIf(GetDrValue(pDrAuthority, "x0907Delete") = "", False, GetDrValue(pDrAuthority, "x0907Delete"))

        vpSec0902EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x0902EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x0902EDocumentAccess"))
        vpSec0902EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x0902EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x0902EDocumentAdd"))
        vpSec0902EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x0902EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x0902EDocumentEdit"))
        vpSec0902EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x0902EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x0902EDocumentDelete"))
        vpSec0902EditPurchaseCost = IIf(GetDrValue(pDrAuthority, "x0902EditPurchaseCost") = "", False, GetDrValue(pDrAuthority, "x0902EditPurchaseCost"))
        'Rental
        vpSec2101DetDelete = IIf(GetDrValue(pDrAuthority, "x2101DetDelete") = "", False, GetDrValue(pDrAuthority, "x2101DetDelete"))
        vpSec2101Insert = IIf(GetDrValue(pDrAuthority, "x2101Insert") = "", False, GetDrValue(pDrAuthority, "x2101Insert"))
        vpSec2101Print = IIf(GetDrValue(pDrAuthority, "x2101Print") = "", False, GetDrValue(pDrAuthority, "x2101Print"))
        vpSec2101PrintUnConfirm = IIf(GetDrValue(pDrAuthority, "x2101PrintUnConfirm") = "", False, GetDrValue(pDrAuthority, "x2101PrintUnConfirm"))
        vpSec2101ESchEnd = IIf(GetDrValue(pDrAuthority, "x2101ESchEnd") = "", False, GetDrValue(pDrAuthority, "x2101ESchEnd"))
        vpSec2101ELastBillTo = IIf(GetDrValue(pDrAuthority, "x2101ELastBillTo") = "", False, GetDrValue(pDrAuthority, "x2101ELastBillTo"))
        vpSec2101ELastEndEdit = IIf(GetDrValue(pDrAuthority, "x2101ELastEndEdit") = "", False, GetDrValue(pDrAuthority, "x2101ELastEndEdit"))
        vpsec2101EInternalNotes = IIf(GetDrValue(pDrAuthority, "x2101EInternalNotes") = "", False, GetDrValue(pDrAuthority, "x2101EInternalNotes"))
        vpsec2101EDeliveryDate = IIf(GetDrValue(pDrAuthority, "x2101EDeliveryDate") = "", False, GetDrValue(pDrAuthority, "x2101EDeliveryDate"))
        vpSec2101EditContractType = IIf(GetDrValue(pDrAuthority, "x2101EditContractType") = "", False, GetDrValue(pDrAuthority, "x2101EditContractType"))
        vpSec2101ChStVoid = IIf(GetDrValue(pDrAuthority, "x2101ChStVoid") = "", False, GetDrValue(pDrAuthority, "x2101ChStVoid"))

        vpSec2105Insert = IIf(GetDrValue(pDrAuthority, "x2105Insert") = "", False, GetDrValue(pDrAuthority, "x2105Insert"))
        vpSec2105Print = IIf(GetDrValue(pDrAuthority, "x2105Print") = "", False, GetDrValue(pDrAuthority, "x2105Print"))

        vpSec2119GenAdd = IIf(GetDrValue(pDrAuthority, "x2119GenAdd") = "", False, GetDrValue(pDrAuthority, "x2119GenAdd"))
        vpSec2107Insert = IIf(GetDrValue(pDrAuthority, "x2107Insert") = "", False, GetDrValue(pDrAuthority, "x2107Insert"))
        vpSec2107Print = IIf(GetDrValue(pDrAuthority, "x2107Print") = "", False, GetDrValue(pDrAuthority, "x2107Print"))

        vpSec2111LastService = IIf(GetDrValue(pDrAuthority, "x2111LastService") = "", False, GetDrValue(pDrAuthority, "x2111LastService"))
        vpSec2111RentalCostValue = IIf(GetDrValue(pDrAuthority, "x2111RentalCostValue") = "", False, GetDrValue(pDrAuthority, "x2111RentalCostValue"))
        vpSec2111EDocumentAccess = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111EDocumentAccess"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111EDocumentAccess"))))
        vpSec2111EDocumentAdd = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111EDocumentAdd"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111EDocumentAdd"))))
        vpSec2111EDocumentEdit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111EDocumentEdit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111EDocumentEdit"))))
        vpSec2111EDocumentDelete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111EDocumentDelete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111EDocumentDelete"))))
        vpSec2111EDocumentConfidential = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111EDocumentConfidential"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111EDocumentConfidential"))))

        vpSec2111AssetPurchase = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111AssetPurchase"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111AssetPurchase"))))
        vpSec2111AssetSold = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111AssetSold"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111AssetSold"))))
        vpSec2111AssetMarketCost = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111AssetMarketCost"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111AssetMarketCost"))))
        vpSec2111AssetOthers = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111AssetOthers"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111AssetOthers"))))
        vpSec2111AssetFinanceInfo = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111AssetFinanceInfo"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111AssetFinanceInfo"))))
        vpSec2111AssetProfitAndLoss = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111AssetProfitAndLoss"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2111AssetProfitAndLoss"))))
        vpSec2111AssetEditPurchaseCost = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0902EditPurchaseCost"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x0902EditPurchaseCost"))))

        vpSec2121Delete = IIf(GetDrValue(pDrAuthority, "x2121Delete") = "", False, GetDrValue(pDrAuthority, "x2121Delete"))
        vpSec2121Edit = IIf(GetDrValue(pDrAuthority, "x2121Edit") = "", False, GetDrValue(pDrAuthority, "x2121Edit"))
        vpSec2121Add = IIf(GetDrValue(pDrAuthority, "x2121Add") = "", False, GetDrValue(pDrAuthority, "x2121Add"))
        vpSec2121 = IIf(GetDrValue(pDrAuthority, "x2121") = "", False, GetDrValue(pDrAuthority, "x2121"))
        vpSec2122 = IIf(GetDrValue(pDrAuthority, "x2122") = "", False, GetDrValue(pDrAuthority, "x2122"))
        vpSec2123 = IIf(GetDrValue(pDrAuthority, "x2123") = "", False, GetDrValue(pDrAuthority, "x2123"))
        vpSec2124 = IIf(GetDrValue(pDrAuthority, "x2124") = "", False, GetDrValue(pDrAuthority, "x2124"))
        vpSec2125 = IIf(GetDrValue(pDrAuthority, "x2125") = "", False, GetDrValue(pDrAuthority, "x2125"))
        vpSec2126 = IIf(GetDrValue(pDrAuthority, "x2126") = "", False, GetDrValue(pDrAuthority, "x2126"))

        vpSec2113EDocumentAccess = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2113EDocumentAccess"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2113EDocumentAccess"))))
        vpSec2113EDocumentAdd = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2113EDocumentAdd"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2113EDocumentAdd"))))
        vpSec2113EDocumentEdit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2113EDocumentEdit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2113EDocumentEdit"))))
        vpSec2113EDocumentDelete = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2113EDocumentDelete"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2113EDocumentDelete"))))

        vpSec0210ClientAccount = IIf(GetDrValue(pDrAuthority, "x0210ClientAccount") = "", False, GetDrValue(pDrAuthority, "x0210ClientAccount"))
        vpSec0211ProLateCharges = IIf(GetDrValue(pDrAuthority, "x0211ProLateCharges") = "", False, GetDrValue(pDrAuthority, "x0211ProLateCharges"))
        vpSec2101EditContact = IIf(GetDrValue(pDrAuthority, "x2101EditContact") = "", False, GetDrValue(pDrAuthority, "x2101EditContact"))
        vpsec2101EditBillContact = IIf(GetDrValue(pDrAuthority, "x2101EditBillContact") = "", False, GetDrValue(pDrAuthority, "x2101EditBillContact"))
        vpsec2101EditTerm = IIf(GetDrValue(pDrAuthority, "x2101EditTerm") = "", False, GetDrValue(pDrAuthority, "x2101EditTerm"))
        vpsec2101EditDetIns = IIf(GetDrValue(pDrAuthority, "x2101EditDetailsInsExcess") = "", False, GetDrValue(pDrAuthority, "x2101EditDetailsInsExcess"))
        vpsec2101AddSpecialWORev = IIf(GetDrValue(pDrAuthority, "x2101AddSpecialWOReverse") = "", False, GetDrValue(pDrAuthority, "x2101AddSpecialWOReverse"))
        vpsec2101EditSpecialWORev = IIf(GetDrValue(pDrAuthority, "x2101EditSpecialWOReverse") = "", False, GetDrValue(pDrAuthority, "x2101EditSpecialWOReverse"))
        vpsec2101EditItemPriceWORev = IIf(GetDrValue(pDrAuthority, "x2101EditItemPriceWOReverse") = "", False, GetDrValue(pDrAuthority, "x2101EditItemPriceWOReverse"))
        vpSec2101PostWeb = IIf(GetDrValue(pDrAuthority, "x2101PostWeb") = "", False, GetDrValue(pDrAuthority, "x2101PostWeb"))

        vpSec2101EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x2101EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x2101EDocumentAccess"))
        vpSec2101EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x2101EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x2101EDocumentAdd"))
        vpSec2101EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x2101EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x2101EDocumentEdit"))
        vpSec2101EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x2101EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x2101EDocumentDelete"))

        vpSec2105EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x2105EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x2105EDocumentAccess"))
        vpSec2105EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x2105EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x2105EDocumentAdd"))
        vpSec2105EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x2105EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x2105EDocumentEdit"))
        vpSec2105EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x2105EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x2105EDocumentDelete"))

        vpSec2107EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x2107EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x2107EDocumentAccess"))
        vpSec2107EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x2107EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x2107EDocumentAdd"))
        vpSec2107EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x2107EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x2107EDocumentEdit"))
        vpSec2107EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x2107EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x2107EDocumentDelete"))

        vpSec2106EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x2106EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x2106EDocumentAccess"))
        vpSec2106EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x2106EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x2106EDocumentAdd"))
        vpSec2106EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x2106EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x2106EDocumentEdit"))
        vpSec2106EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x2106EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x2106EDocumentDelete"))

        vpSec2106EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x2144") = "", False, GetDrValue(pDrAuthority, "x2144"))
        vpSec2106EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x2144Add") = "", False, GetDrValue(pDrAuthority, "x2144Add"))
        vpSec2106EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x2144CopyAdd") = "", False, GetDrValue(pDrAuthority, "x2144CopyAdd"))
        vpSec2106EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x2144Edit") = "", False, GetDrValue(pDrAuthority, "x2144Edit"))
        vpSec2106EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x2144ChSt") = "", False, GetDrValue(pDrAuthority, "x2144ChSt"))
        vpSec2106EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x2144Confirm") = "", False, GetDrValue(pDrAuthority, "x2144Confirm"))
        vpSec2106EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x2144UnConfirm") = "", False, GetDrValue(pDrAuthority, "x2144UnConfirm"))
        vpSec2106EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x2144Release") = "", False, GetDrValue(pDrAuthority, "x2144Release"))

        '24  
        vpSec2412EditAgreeValue = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412EditAgreeValue"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2412EditAgreeValue"))))
        vpSec2413ApprMode = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2413ApprMode"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2413ApprMode"))))
        vpSec2413AssignServiceRecord = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2413AssignServiceRecord"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2413AssignServiceRecord"))))
        vpSec2413DownloadFromWeb = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2413DownloadFromWeb"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2413DownloadFromWeb"))))
        vpSec2413TabletMessage = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2413TabletMessage"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2413TabletMessage"))))
        vpSec2413TabletMessageEdit = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2413TabletMessageEdit"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2413TabletMessageEdit"))))
        vpSec2414Assign = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2414Assign"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2414Assign"))))
        vpSec2414PR = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2414PR"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2414PR"))))
        vpSec2416Designer = IIf(GetDrValue(pDrAuthority, "x2416Designer") = "", False, GetDrValue(pDrAuthority, "x2416Designer"))
        vpSec2417PostToWeb = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2417PostToWeb"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2417PostToWeb"))))
        vpSec2414ReAsignEvent = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2414ReAsignEvent"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x2414ReAsignEvent"))))
        'ZCLINIC

        vpSec2601Add = IIf(GetDrValue(pDrAuthority, "x2601Add") = "", False, GetDrValue(pDrAuthority, "x2601Add"))
        vpSec2601Edit = IIf(GetDrValue(pDrAuthority, "x2601Edit") = "", False, GetDrValue(pDrAuthority, "x2601Edit"))
        vpSec2601Chst = IIf(GetDrValue(pDrAuthority, "x2601Chst") = "", False, GetDrValue(pDrAuthority, "x2601Chst"))
        vpSec2601Settlement = IIf(GetDrValue(pDrAuthority, "x2601Settlement") = "", False, GetDrValue(pDrAuthority, "x2601Settlement"))
        vpSec2601Refund = IIf(GetDrValue(pDrAuthority, "x2601Refund") = "", False, GetDrValue(pDrAuthority, "x2601Refund"))
        vpSec2601TopUp = IIf(GetDrValue(pDrAuthority, "x2601TopUp") = "", False, GetDrValue(pDrAuthority, "x2601TopUp"))
        vpSec2601Report = IIf(GetDrValue(pDrAuthority, "x2601Report") = "", False, GetDrValue(pDrAuthority, "x2601Report"))
        vpSec2601AddAllergy = IIf(GetDrValue(pDrAuthority, "x2601AddAllergy") = "", False, GetDrValue(pDrAuthority, "x2601AddAllergy"))
        vpSec2601EditAllergy = IIf(GetDrValue(pDrAuthority, "x2601EditAllergy") = "", False, GetDrValue(pDrAuthority, "x2601EditAllergy"))
        vpSec2601DeleteAllergy = IIf(GetDrValue(pDrAuthority, "x2601DeleteAllergy") = "", False, GetDrValue(pDrAuthority, "x2601DeleteAllergy"))
        vpSec2601AddMedi = IIf(GetDrValue(pDrAuthority, "x2601AddMedi") = "", False, GetDrValue(pDrAuthority, "x2601AddMedi"))
        vpSec2601AddMediGrp = IIf(GetDrValue(pDrAuthority, "x2601AddMediGrp") = "", False, GetDrValue(pDrAuthority, "x2601AddMediGrp"))
        vpSec2601EditMedi = IIf(GetDrValue(pDrAuthority, "x2601EditMedi") = "", False, GetDrValue(pDrAuthority, "x2601EditMedi"))
        vpSec2601DeleteMedi = IIf(GetDrValue(pDrAuthority, "x2601DeleteMedi") = "", False, GetDrValue(pDrAuthority, "x2601DeleteMedi"))
        vpSec2601DispenseMedi = IIf(GetDrValue(pDrAuthority, "x2601DispenseMedi") = "", False, GetDrValue(pDrAuthority, "x2601DispenseMedi"))
        vpSec2601UnDispenseMedi = IIf(GetDrValue(pDrAuthority, "x2601UnDispenseMedi") = "", False, GetDrValue(pDrAuthority, "x2601UnDispenseMedi"))
        vpSec2601PrintSlipMedi = IIf(GetDrValue(pDrAuthority, "x2601PrintSlipMedi") = "", False, GetDrValue(pDrAuthority, "x2601PrintSlipMedi"))
        vpSec2601PrintMedi = IIf(GetDrValue(pDrAuthority, "x2601PrintMedi") = "", False, GetDrValue(pDrAuthority, "x2601PrintMedi"))
        vpSec2614NoofPatient = IIf(GetDrValue(pDrAuthority, "x2614NoofPatient") = "", False, GetDrValue(pDrAuthority, "x2614NoofPatient"))
        '[CHENGWENKAI/]ST201306-176 1620 28062013



        'ACCOUNT
        vpSec0202CashFlowProjection = IIf(GetDrValue(pDrAuthority, "x0202CashFlowProjection") = "", False, GetDrValue(pDrAuthority, "x0202CashFlowProjection"))

        vpSec0205EFile = IIf(GetDrValue(pDrAuthority, "x0205EFile") = "", False, GetDrValue(pDrAuthority, "x0205EFile"))
        vpSec0205EUnFile = IIf(GetDrValue(pDrAuthority, "x0205EUnFile") = "", False, GetDrValue(pDrAuthority, "x0205EUnFile"))
        vpSec0207EFile = IIf(GetDrValue(pDrAuthority, "x0207EFile") = "", False, GetDrValue(pDrAuthority, "x0207EFile"))
        vpSec0207EDocumentConfidential = IIf(GetDrValue(pDrAuthority, "x0207EDocumentConfidential") = "", False, GetDrValue(pDrAuthority, "x0207EDocumentConfidential"))
        vpSec0206EDocumentConfidential = IIf(GetDrValue(pDrAuthority, "x0206EDocumentConfidential") = "", False, GetDrValue(pDrAuthority, "x0206EDocumentConfidential"))
        vpSec0205EDocumentConfidential = IIf(GetDrValue(pDrAuthority, "x0205EDocumentConfidential") = "", False, GetDrValue(pDrAuthority, "x0205EDocumentConfidential"))
        vpSec0204EDocumentConfidential = IIf(GetDrValue(pDrAuthority, "x0204EDocumentConfidential") = "", False, GetDrValue(pDrAuthority, "x0204EDocumentConfidential"))
        vpSec0203EDocumentConfidential = IIf(GetDrValue(pDrAuthority, "x0203EDocumentConfidential") = "", False, GetDrValue(pDrAuthority, "x0203EDocumentConfidential"))

        vpSec0207EUnFile = IIf(GetDrValue(pDrAuthority, "x0207EUnFile") = "", False, GetDrValue(pDrAuthority, "x0207EUnFile"))
        vpSec0207EditAvgCost = IIf(GetDrValue(pDrAuthority, "x0207EditAvgCost") = "", False, GetDrValue(pDrAuthority, "x0207EditAvgCost"))
        vpSec0207ChangePrice = IIf(GetDrValue(pDrAuthority, "x0207ChangePrice") = "", False, GetDrValue(pDrAuthority, "x0207ChangePrice"))
        vpSec0207ApplyDiscount = IIf(GetDrValue(pDrAuthority, "x0207ApplyDiscount") = "", False, GetDrValue(pDrAuthority, "x0207ApplyDiscount"))
        vpSec0218EFile = IIf(GetDrValue(pDrAuthority, "x0218EFile") = "", False, GetDrValue(pDrAuthority, "x0218EFile"))
        vpSec0218EUnFile = IIf(GetDrValue(pDrAuthority, "x0218EUnFile") = "", False, GetDrValue(pDrAuthority, "x0218EUnFile"))

        vpSec0205Insert = IIf(GetDrValue(pDrAuthority, "x0205Insert") = "", False, GetDrValue(pDrAuthority, "x0205Insert"))
        vpSec0206Insert = IIf(GetDrValue(pDrAuthority, "x0206Insert") = "", False, GetDrValue(pDrAuthority, "x0206Insert"))
        vpSec0204Insert = IIf(GetDrValue(pDrAuthority, "x0204Insert") = "", False, GetDrValue(pDrAuthority, "x0204Insert"))
        vpSec0205EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x0205EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x0205EDocumentAccess"))
        vpSec0205EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x0205EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x0205EDocumentAdd"))
        vpSec0205EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x0205EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x0205EDocumentEdit"))
        vpSec0205EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x0205EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x0205EDocumentDelete"))
        vpSec0205ESubmit = IIf(GetDrValue(pDrAuthority, "x0205ESubmit") = "", False, GetDrValue(pDrAuthority, "x0205ESubmit"))
        vpSec0205UnSubmit = IIf(GetDrValue(pDrAuthority, "x0205UnSubmit") = "", False, GetDrValue(pDrAuthority, "x0205UnSubmit"))
        vpSec0205Issue = IIf(GetDrValue(pDrAuthority, "x0205IssueOut") = "", False, GetDrValue(pDrAuthority, "x0205IssueOut"))
        vpSec0205UnIssue = IIf(GetDrValue(pDrAuthority, "x0205UnIssueOut") = "", False, GetDrValue(pDrAuthority, "x0205UnIssueOut"))

        vpSec0207ESubmit = IIf(GetDrValue(pDrAuthority, "x0207ESubmit") = "", False, GetDrValue(pDrAuthority, "x0207ESubmit"))
        vpSec0207UnSubmit = IIf(GetDrValue(pDrAuthority, "x0207UnSubmit") = "", False, GetDrValue(pDrAuthority, "x0207UnSubmit"))

        vpSec0207EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x0207EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x0207EDocumentAccess"))
        vpSec0207EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x0207EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x0207EDocumentAdd"))
        vpSec0207EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x0207EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x0207EDocumentEdit"))
        vpSec0207EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x0207EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x0207EDocumentDelete"))

        vpSec0206EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x0206EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x0206EDocumentAccess"))
        vpSec0206EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x0206EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x0206EDocumentAdd"))
        vpSec0206EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x0206EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x0206EDocumentEdit"))
        vpSec0206EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x0206EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x0206EDocumentDelete"))

        vpSec0206EUnFile = IIf(GetDrValue(pDrAuthority, "x0206EUnFile") = "", False, GetDrValue(pDrAuthority, "x0206EUnFile"))
        vpSec0206EFile = IIf(GetDrValue(pDrAuthority, "x0206EFile") = "", False, GetDrValue(pDrAuthority, "x0206EFile"))

        vpSec0204EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x0204EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x0204EDocumentAccess"))
        vpSec0204EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x0204EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x0204EDocumentAdd"))
        vpSec0204EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x0204EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x0204EDocumentEdit"))
        vpSec0204EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x0204EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x0204EDocumentDelete"))

        vpSec0203EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x0203EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x0203EDocumentAccess"))
        vpSec0203EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x0203EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x0203EDocumentAdd"))
        vpSec0203EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x0203EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x0203EDocumentEdit"))
        vpSec0203EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x0203EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x0203EDocumentDelete"))

        vpSec0218EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x0218EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x0218EDocumentAccess"))
        vpSec0218EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x0218EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x0218EDocumentAdd"))
        vpSec0218EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x0218EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x0218EDocumentEdit"))
        vpSec0218EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x0218EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x0218EDocumentDelete"))
        vpSec0218ESubmit = IIf(GetDrValue(pDrAuthority, "x0218ESubmit") = "", False, GetDrValue(pDrAuthority, "x0218ESubmit"))
        vpSec0218UnSubmit = IIf(GetDrValue(pDrAuthority, "x0218UnSubmit") = "", False, GetDrValue(pDrAuthority, "x0218UnSubmit"))

        vpSec0227EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x0227EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x0227EDocumentAccess"))
        vpSec0227EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x0227EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x0227EDocumentAdd"))
        vpSec0227EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x0227EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x0227EDocumentEdit"))
        vpSec0227EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x0227EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x0227EDocumentDelete"))
        vpSec0227ESubmit = IIf(GetDrValue(pDrAuthority, "x0227ESubmit") = "", False, GetDrValue(pDrAuthority, "x0227ESubmit"))
        vpSec0227UnSubmit = IIf(GetDrValue(pDrAuthority, "x0227UnSubmit") = "", False, GetDrValue(pDrAuthority, "x0227UnSubmit"))

        vpSec1404EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x1404EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x1404EDocumentAccess"))
        vpSec1404EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x1404EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x1404EDocumentAdd"))
        vpSec1404EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x1404EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x1404EDocumentEdit"))
        vpSec1404EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x1404EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x1404EDocumentDelete"))

        vpSec1412EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x1412EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x1412EDocumentAccess"))
        vpSec1412EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x1412EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x1412EDocumentAdd"))
        vpSec1412EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x1412EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x1412EDocumentEdit"))
        vpSec1412EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x1412EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x1412EDocumentDelete"))

        vpSec1434Access = IIf(GetDrValue(pDrAuthority, "x1434Access") = "", False, GetDrValue(pDrAuthority, "x1434Access"))
        vpSec1434Add = IIf(GetDrValue(pDrAuthority, "x1434Add") = "", False, GetDrValue(pDrAuthority, "x1434Add"))
        vpSec1434Edit = IIf(GetDrValue(pDrAuthority, "x1434Edit") = "", False, GetDrValue(pDrAuthority, "x1434Edit"))
        vpSec1434Delete = IIf(GetDrValue(pDrAuthority, "x1434Delete") = "", False, GetDrValue(pDrAuthority, "x1434Delete"))

        vpSec1434EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x1434EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x1434EDocumentAccess"))
        vpSec1434EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x1434EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x1434EDocumentAdd"))
        vpSec1434EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x1434EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x1434EDocumentEdit"))
        vpSec1434EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x1434EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x1434EDocumentDelete"))

        vpSec1435 = IIf(GetDrValue(pDrAuthority, "x1435") = "", False, GetDrValue(pDrAuthority, "x1435"))
        vpSec1435Add = IIf(GetDrValue(pDrAuthority, "x1435Add") = "", False, GetDrValue(pDrAuthority, "x1435Add"))
        vpSec1435Edit = IIf(GetDrValue(pDrAuthority, "x1435Edit") = "", False, GetDrValue(pDrAuthority, "x1435Edit"))
        vpSec1435Delete = IIf(GetDrValue(pDrAuthority, "x1435Delete") = "", False, GetDrValue(pDrAuthority, "x1435Delete"))

        vpSec1436ViewCost = IIf(GetDrValue(pDrAuthority, "x1436ViewCost") = "", False, GetDrValue(pDrAuthority, "x1436ViewCost"))
        vpSec1436AccessGeneral = IIf(GetDrValue(pDrAuthority, "x1436AccessGeneral") = "", False, GetDrValue(pDrAuthority, "x1436AccessGeneral"))
        vpSec1436AccessSales = IIf(GetDrValue(pDrAuthority, "x1436AccessSales") = "", False, GetDrValue(pDrAuthority, "x1436AccessSales"))
        vpSec1436CostPurchase = IIf(GetDrValue(pDrAuthority, "x1436CostPurchase") = "", False, GetDrValue(pDrAuthority, "x1436CostPurchase"))
        vpSec1436Incoming = IIf(GetDrValue(pDrAuthority, "x1436Incoming") = "", False, GetDrValue(pDrAuthority, "x1436Incoming"))
        vpSec1436BOM = IIf(GetDrValue(pDrAuthority, "x1436BOM") = "", False, GetDrValue(pDrAuthority, "x1436BOM"))

        vpSec1007EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x1007EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x1007EDocumentAccess"))
        vpSec1003ViewConfidential = IIf(GetDrValue(pDrAuthority, "x1003ViewConfidential") = "", False, GetDrValue(pDrAuthority, "x1003ViewConfidential"))
        vpSec1007EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x1007EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x1007EDocumentAdd"))
        vpSec1007EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x1007EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x1007EDocumentEdit"))
        vpSec1007EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x1007EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x1007EDocumentDelete"))

        vpSec0203Insert = IIf(GetDrValue(pDrAuthority, "x0203Insert") = "", False, GetDrValue(pDrAuthority, "x0203Insert"))
        vpSec0605Insert = IIf(GetDrValue(pDrAuthority, "x0605Insert") = "", False, GetDrValue(pDrAuthority, "x0605Insert"))
        'CONTACT
        vpSec0304ChSt = IIf(GetDrValue(pDrAuthority, "x0304ChSt") = "", False, GetDrValue(pDrAuthority, "x0304ChSt"))
        vpSec0304Print = IIf(GetDrValue(pDrAuthority, "x0304Print") = "", False, GetDrValue(pDrAuthority, "x0304Print"))
        vpSec0303EditAcct = IIf(GetDrValue(pDrAuthority, "x0303EditAcct") = "", False, GetDrValue(pDrAuthority, "x0303EditAcct"))
        'PEST
        vpSec3201 = IIf(GetDrValue(pDrAuthority, "X3201") = "", False, GetDrValue(pDrAuthority, "x3201"))
        vpSec3201Add = IIf(GetDrValue(pDrAuthority, "X3201Add") = "", False, GetDrValue(pDrAuthority, "x3201Add"))
        vpSec3201Edit = IIf(GetDrValue(pDrAuthority, "X3201Edit") = "", False, GetDrValue(pDrAuthority, "x3201Edit"))
        vpSec3201Delete = IIf(GetDrValue(pDrAuthority, "X3201Delete") = "", False, GetDrValue(pDrAuthority, "x3201Delete"))
        vpSec3202 = IIf(GetDrValue(pDrAuthority, "X3202") = "", False, GetDrValue(pDrAuthority, "x3202"))
        vpSec3202Add = IIf(GetDrValue(pDrAuthority, "X3202Add") = "", False, GetDrValue(pDrAuthority, "x3202Add"))
        vpSec3202Edit = IIf(GetDrValue(pDrAuthority, "X3202Edit") = "", False, GetDrValue(pDrAuthority, "x3202Edit"))
        vpSec3202Delete = IIf(GetDrValue(pDrAuthority, "X3202Delete") = "", False, GetDrValue(pDrAuthority, "x3202Delete"))
        vpSec3203 = IIf(GetDrValue(pDrAuthority, "X3203") = "", False, GetDrValue(pDrAuthority, "x3203"))
        vpSec3203Add = IIf(GetDrValue(pDrAuthority, "X3203Add") = "", False, GetDrValue(pDrAuthority, "x3203Add"))
        vpSec3203Edit = IIf(GetDrValue(pDrAuthority, "X3203Edit") = "", False, GetDrValue(pDrAuthority, "x3203Edit"))
        vpSec3203Delete = IIf(GetDrValue(pDrAuthority, "X3203Delete") = "", False, GetDrValue(pDrAuthority, "x3203Delete"))
        vpSec3204 = IIf(GetDrValue(pDrAuthority, "X3204") = "", False, GetDrValue(pDrAuthority, "x3204"))
        vpSec3204Add = IIf(GetDrValue(pDrAuthority, "X3204Add") = "", False, GetDrValue(pDrAuthority, "x3204Add"))
        vpSec3204Edit = IIf(GetDrValue(pDrAuthority, "X3204Edit") = "", False, GetDrValue(pDrAuthority, "x3204Edit"))
        vpSec3204Delete = IIf(GetDrValue(pDrAuthority, "X3204Delete") = "", False, GetDrValue(pDrAuthority, "x3204Delete"))
        vpSec3205 = IIf(GetDrValue(pDrAuthority, "X3205") = "", False, GetDrValue(pDrAuthority, "x3205"))
        vpSec3205Add = IIf(GetDrValue(pDrAuthority, "X3205Add") = "", False, GetDrValue(pDrAuthority, "x3205Add"))
        vpSec3205Edit = IIf(GetDrValue(pDrAuthority, "X3205Edit") = "", False, GetDrValue(pDrAuthority, "x3205Edit"))
        vpSec3205Delete = IIf(GetDrValue(pDrAuthority, "X3205Delete") = "", False, GetDrValue(pDrAuthority, "x3205Delete"))
        vpSec3206 = IIf(GetDrValue(pDrAuthority, "X3206") = "", False, GetDrValue(pDrAuthority, "x3206"))
        vpSec3206Add = IIf(GetDrValue(pDrAuthority, "X3206Add") = "", False, GetDrValue(pDrAuthority, "x3206Add"))
        vpSec3206Edit = IIf(GetDrValue(pDrAuthority, "X3206Edit") = "", False, GetDrValue(pDrAuthority, "x3206Edit"))
        vpSec3206Delete = IIf(GetDrValue(pDrAuthority, "X3206Delete") = "", False, GetDrValue(pDrAuthority, "x3206Delete"))
        vpSec3207 = IIf(GetDrValue(pDrAuthority, "X3207") = "", False, GetDrValue(pDrAuthority, "x3207"))
        vpSec3207Add = IIf(GetDrValue(pDrAuthority, "X3207Add") = "", False, GetDrValue(pDrAuthority, "x3207Add"))
        vpSec3207Edit = IIf(GetDrValue(pDrAuthority, "X3207Edit") = "", False, GetDrValue(pDrAuthority, "x3207Edit"))
        vpSec3207Delete = IIf(GetDrValue(pDrAuthority, "X3207Delete") = "", False, GetDrValue(pDrAuthority, "x3207Delete"))

        vpSec3208 = IIf(GetDrValue(pDrAuthority, "X3208") = "", False, GetDrValue(pDrAuthority, "x3208"))
        vpSec3208Add = IIf(GetDrValue(pDrAuthority, "X3208Add") = "", False, GetDrValue(pDrAuthority, "x3208Add"))
        vpSec3208Edit = IIf(GetDrValue(pDrAuthority, "X3208Edit") = "", False, GetDrValue(pDrAuthority, "x3208Edit"))
        vpSec3208Delete = IIf(GetDrValue(pDrAuthority, "X3208Delete") = "", False, GetDrValue(pDrAuthority, "x3208Delete"))

        '33 I-EATS
        vpSec3301 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3301"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3301"))))
        vpSec3302 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3302"))))
        vpSec3303 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3303"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3303"))))
        vpSec3304 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3304"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3304"))))
        vpSec3305 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3305"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3305"))))
        vpSec3306 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3306"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3306"))))
        vpSec3307 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3307"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3307"))))
        vpSec3308 = IIf(cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3308"))) = "", False, cls00Regional.Nothing_toString(pDrAuthority.GetValue(pDrAuthority.GetOrdinal("x3308"))))

        'LOGISTICS
        '[RAGU] [ST201307-000191] [20130731]

        vpSec2901 = IIf(GetDrValue(pDrAuthority, "X2901") = "", False, GetDrValue(pDrAuthority, "x2901"))
        vpSec2901Add = IIf(GetDrValue(pDrAuthority, "X2901Add") = "", False, GetDrValue(pDrAuthority, "x2901Add"))
        vpSec2901Edit = IIf(GetDrValue(pDrAuthority, "X2901Edit") = "", False, GetDrValue(pDrAuthority, "x2901Edit"))
        vpSec2901Delete = IIf(GetDrValue(pDrAuthority, "X2901Delete") = "", False, GetDrValue(pDrAuthority, "x2901Delete"))
        vpSec2902 = IIf(GetDrValue(pDrAuthority, "X2902") = "", False, GetDrValue(pDrAuthority, "x2902"))
        vpSec2902Add = IIf(GetDrValue(pDrAuthority, "X2902Add") = "", False, GetDrValue(pDrAuthority, "x2902Add"))
        vpSec2902Edit = IIf(GetDrValue(pDrAuthority, "X2902Edit") = "", False, GetDrValue(pDrAuthority, "x2902Edit"))
        vpSec2902Delete = IIf(GetDrValue(pDrAuthority, "X2902Delete") = "", False, GetDrValue(pDrAuthority, "x2902Delete"))
        vpSec2903 = IIf(GetDrValue(pDrAuthority, "X2903") = "", False, GetDrValue(pDrAuthority, "x2903"))
        vpSec2903Add = IIf(GetDrValue(pDrAuthority, "X2903Add") = "", False, GetDrValue(pDrAuthority, "x2903Add"))
        vpSec2903Edit = IIf(GetDrValue(pDrAuthority, "X2903Edit") = "", False, GetDrValue(pDrAuthority, "x2903Edit"))
        vpSec2903Delete = IIf(GetDrValue(pDrAuthority, "X2903Delete") = "", False, GetDrValue(pDrAuthority, "x2903Delete"))
        vpSec2904 = IIf(GetDrValue(pDrAuthority, "X2904") = "", False, GetDrValue(pDrAuthority, "x2904"))
        vpSec2904Add = IIf(GetDrValue(pDrAuthority, "X2904Add") = "", False, GetDrValue(pDrAuthority, "x2904Add"))
        vpSec2904Edit = IIf(GetDrValue(pDrAuthority, "X2904Edit") = "", False, GetDrValue(pDrAuthority, "x2904Edit"))
        vpSec2904Delete = IIf(GetDrValue(pDrAuthority, "X2904Delete") = "", False, GetDrValue(pDrAuthority, "x2904Delete"))
        vpSec2905 = IIf(GetDrValue(pDrAuthority, "X2905") = "", False, GetDrValue(pDrAuthority, "x2905"))
        vpSec2905Add = IIf(GetDrValue(pDrAuthority, "X2905Add") = "", False, GetDrValue(pDrAuthority, "x2905Add"))
        vpSec2905Edit = IIf(GetDrValue(pDrAuthority, "X2905Edit") = "", False, GetDrValue(pDrAuthority, "x2905Edit"))
        vpSec2905Delete = IIf(GetDrValue(pDrAuthority, "X2905Delete") = "", False, GetDrValue(pDrAuthority, "x2905Delete"))
        '[/RAGU] [ST201307-000191] [20130731]

        '[RAGU][ST201307-000193] [20130801]
        vpSec2901Chst = IIf(GetDrValue(pDrAuthority, "X2901Chst") = "", False, GetDrValue(pDrAuthority, "X2901Chst"))
        vpSec2901Update = IIf(GetDrValue(pDrAuthority, "X2901Update") = "", False, GetDrValue(pDrAuthority, "X2901Update"))
        vpSec2901Reverse = IIf(GetDrValue(pDrAuthority, "X2901Reverse") = "", False, GetDrValue(pDrAuthority, "X2901Reverse"))
        vpSec2901Print = IIf(GetDrValue(pDrAuthority, "X2901Print") = "", False, GetDrValue(pDrAuthority, "X2901Print"))
        vpSec2904Chst = IIf(GetDrValue(pDrAuthority, "X2904Chst") = "", False, GetDrValue(pDrAuthority, "X2904Chst"))
        '[/RAGU][ST201307-000193] [20130801]

        '[SEN] [ST201308-000104]

        vpSec2906 = IIf(GetDrValue(pDrAuthority, "X2906") = "", False, GetDrValue(pDrAuthority, "x2906"))
        vpSec2906Add = IIf(GetDrValue(pDrAuthority, "X2906Add") = "", False, GetDrValue(pDrAuthority, "x2906Add"))
        vpSec2906Edit = IIf(GetDrValue(pDrAuthority, "X2906Edit") = "", False, GetDrValue(pDrAuthority, "x2906Edit"))
        vpSec2906Delete = IIf(GetDrValue(pDrAuthority, "X2906Delete") = "", False, GetDrValue(pDrAuthority, "x2906Delete"))
        vpSec2907 = IIf(GetDrValue(pDrAuthority, "X2907") = "", False, GetDrValue(pDrAuthority, "x2907"))
        vpSec2907Add = IIf(GetDrValue(pDrAuthority, "X2907Add") = "", False, GetDrValue(pDrAuthority, "x2907Add"))
        vpSec2907Edit = IIf(GetDrValue(pDrAuthority, "X2907Edit") = "", False, GetDrValue(pDrAuthority, "x2907Edit"))
        vpSec2907Delete = IIf(GetDrValue(pDrAuthority, "X2907Delete") = "", False, GetDrValue(pDrAuthority, "x2907Delete"))
        vpSec2908 = IIf(GetDrValue(pDrAuthority, "X2908") = "", False, GetDrValue(pDrAuthority, "x2908"))
        vpSec2908Add = IIf(GetDrValue(pDrAuthority, "X2908Add") = "", False, GetDrValue(pDrAuthority, "x2908Add"))
        vpSec2908Edit = IIf(GetDrValue(pDrAuthority, "X2908Edit") = "", False, GetDrValue(pDrAuthority, "x2908Edit"))
        vpSec2908Delete = IIf(GetDrValue(pDrAuthority, "X2908Delete") = "", False, GetDrValue(pDrAuthority, "x2908Delete"))
        vpSec2909 = IIf(GetDrValue(pDrAuthority, "X2909") = "", False, GetDrValue(pDrAuthority, "x2909"))
        vpSec2909Add = IIf(GetDrValue(pDrAuthority, "X2909Add") = "", False, GetDrValue(pDrAuthority, "x2909Add"))
        vpSec2909Edit = IIf(GetDrValue(pDrAuthority, "X2909Edit") = "", False, GetDrValue(pDrAuthority, "x2909Edit"))
        vpSec2909Delete = IIf(GetDrValue(pDrAuthority, "X2909Delete") = "", False, GetDrValue(pDrAuthority, "x2909Delete"))
        vpSec2910 = IIf(GetDrValue(pDrAuthority, "X2910") = "", False, GetDrValue(pDrAuthority, "x2910"))
        vpSec2910Add = IIf(GetDrValue(pDrAuthority, "X2910Add") = "", False, GetDrValue(pDrAuthority, "x2910Add"))
        vpSec2910Edit = IIf(GetDrValue(pDrAuthority, "X2910Edit") = "", False, GetDrValue(pDrAuthority, "x2910Edit"))
        vpSec2910Delete = IIf(GetDrValue(pDrAuthority, "X2910Delete") = "", False, GetDrValue(pDrAuthority, "x2910Delete"))


        vpSec2906Chst = IIf(GetDrValue(pDrAuthority, "X2906Chst") = "", False, GetDrValue(pDrAuthority, "X2906Chst"))
        vpSec2906Update = IIf(GetDrValue(pDrAuthority, "X2906Update") = "", False, GetDrValue(pDrAuthority, "X2906Update"))
        vpSec2906Reverse = IIf(GetDrValue(pDrAuthority, "X2906Reverse") = "", False, GetDrValue(pDrAuthority, "X2906Reverse"))
        vpSec2906Print = IIf(GetDrValue(pDrAuthority, "X2906Print") = "", False, GetDrValue(pDrAuthority, "X2906Print"))
        vpSec2909Chst = IIf(GetDrValue(pDrAuthority, "X2909Chst") = "", False, GetDrValue(pDrAuthority, "X2909Chst"))

        vpSec0207EditConsoldt = IIf(GetDrValue(pDrAuthority, "x0207EditConsoldt") = "", False, GetDrValue(pDrAuthority, "x0207EditConsoldt"))

        'ZWHEELS RESET HP DATES
        vpSec0535 = IIf(GetDrValue(pDrAuthority, "x0535") = "", False, GetDrValue(pDrAuthority, "x0535"))

        ' Project
        vpSec1209EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x1209EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x1209EDocumentAccess"))
        vpSec1209EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x1209EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x1209EDocumentAdd"))
        vpSec1209EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x1209EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x1209EDocumentEdit"))
        vpSec1209EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x1209EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x1209EDocumentDelete"))

        vpSec1209_2EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x1209_2EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x1209_2EDocumentAccess"))
        vpSec1209_2EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x1209_2EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x1209_2EDocumentAdd"))
        vpSec1209_2EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x1209_2EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x1209_2EDocumentEdit"))
        vpSec1209_2EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x1209_2EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x1209_2EDocumentDelete"))

        vpSec1212EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x1212EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x1212EDocumentAccess"))
        vpSec1212EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x1212EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x1212EDocumentAdd"))
        vpSec1212EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x1212EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x1212EDocumentEdit"))
        vpSec1212EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x1212EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x1212EDocumentDelete"))
        vpSec1212_SubEDocumentAccess = IIf(GetDrValue(pDrAuthority, "x1212_SubEDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x1212_SubEDocumentAccess"))
        vpSec1212_SubEDocumentAdd = IIf(GetDrValue(pDrAuthority, "x1212_SubEDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x1212_SubEDocumentAdd"))
        vpSec1212_SubEDocumentEdit = IIf(GetDrValue(pDrAuthority, "x1212_SubEDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x1212_SubEDocumentEdit"))
        vpSec1212_SubEDocumentDelete = IIf(GetDrValue(pDrAuthority, "x1212_SubEDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x1212_SubEDocumentDelete"))

        vpSec1217EDocumentConfidential = IIf(GetDrValue(pDrAuthority, "x1217EDocumentConfidential") = "", False, GetDrValue(pDrAuthority, "x1217EDocumentConfidential"))
        vpSec1209EDocumentConfidential = IIf(GetDrValue(pDrAuthority, "x1209EDocumentConfidential") = "", False, GetDrValue(pDrAuthority, "x1209EDocumentConfidential"))
        vpSec1209_2EDocumentConfidential = IIf(GetDrValue(pDrAuthority, "x1209_2EDocumentConfidential") = "", False, GetDrValue(pDrAuthority, "x1209_2EDocumentConfidential"))
        vpSec1212_SubEDocumentConfidential = IIf(GetDrValue(pDrAuthority, "x1212_SubEDocumentConfidential") = "", False, GetDrValue(pDrAuthority, "x1212_SubEDocumentConfidential"))
        vpSec1212EDocumentConfidential = IIf(GetDrValue(pDrAuthority, "x1212EDocumentConfidential") = "", False, GetDrValue(pDrAuthority, "x1212EDocumentConfidential"))
        vpSec1207EDocumentConfidential = IIf(GetDrValue(pDrAuthority, "x1207EDocumentConfidential") = "", False, GetDrValue(pDrAuthority, "x1207EDocumentConfidential"))

        vpSec1207EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x1207EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x1207EDocumentAccess"))
        vpSec1207EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x1207EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x1207EDocumentAdd"))
        vpSec1207EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x1207EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x1207EDocumentEdit"))
        vpSec1207EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x1207EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x1207EDocumentDelete"))

        vpSec1217EDocumentAccess = IIf(GetDrValue(pDrAuthority, "x1217EDocumentAccess") = "", False, GetDrValue(pDrAuthority, "x1217EDocumentAccess"))
        vpSec1217EDocumentAdd = IIf(GetDrValue(pDrAuthority, "x1217EDocumentAdd") = "", False, GetDrValue(pDrAuthority, "x1217EDocumentAdd"))
        vpSec1217EDocumentEdit = IIf(GetDrValue(pDrAuthority, "x1217EDocumentEdit") = "", False, GetDrValue(pDrAuthority, "x1217EDocumentEdit"))
        vpSec1217EDocumentDelete = IIf(GetDrValue(pDrAuthority, "x1217EDocumentDelete") = "", False, GetDrValue(pDrAuthority, "x1217EDocumentDelete"))
    End Sub

#End Region

    Function GroupAuthority_Exist(ByVal vGroupAuthority As String) As Boolean
        GroupAuthority_Exist = False
        Dim ds05GroupAuthority As New DataSet, strSql As String

        strSql = "SELECT GroupAuthority FROM m05GroupAuthority WHERE GroupAuthority = '" & cls00Regional.String_Filter(vGroupAuthority) & "' "
        ds05GroupAuthority = cls00Connection.getDataSet(strSql, vpConnStr)

        If ds05GroupAuthority.Tables(0).Rows.Count <= 0 Then
            GroupAuthority_Exist = False
        Else
            GroupAuthority_Exist = True
        End If
        ds05GroupAuthority.Clear()
        ds05GroupAuthority.Dispose()
    End Function

    Function SecLevel_Retrieve(ByVal pStaff As String) As Integer
        Try
            SecLevel_Retrieve = False
            Dim dr03Staff As New DataSet, strSql As String

            strSql = "SELECT SecLevel FROM m03Staff WHERE StaffId = '" & UCase(pStaff) & "' "
            dr03Staff = cls00Connection.getDataSet(strSql)

            If RowCount(dr03Staff) <= 0 Then
                SecLevel_Retrieve = 0
            Else
                SecLevel_Retrieve = Val(GetDsValue(dr03Staff, "SecLevel"))
            End If
            dr03Staff.Clear()
            dr03Staff.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Function SecLevel_Compare(ByVal pStaff1 As String, ByVal pStaff2 As String) As Integer
        Dim level1 As Integer
        Dim level2 As Integer

        level1 = SecLevel_Retrieve(pStaff1)
        level2 = SecLevel_Retrieve(pStaff2)

        If level1 > level2 Then
            SecLevel_Compare = 1    'return 1: staff1 has higher level
        ElseIf level2 > level1 Then
            SecLevel_Compare = 2    'return 2: staff2 has higher level
        Else
            SecLevel_Compare = 0    'return 0: staff1 & staff2 has equal level
        End If
    End Function



#Region "M05GrpAuth_LockFeatures     Individual GroupAuthority"
    Public Function GrpAuth_Features(ByVal vGroupAuthority As String, ByVal vModule As String, ByVal vScreenNo As String, ByVal vControlName As String) As Boolean
        GrpAuth_Features = False
        Call cls00Regional.ClearAll_IndividualGrpAuth()
        If vGroupAuthority = "" Or vModule = "" Or vScreenNo = "" Or vControlName = "" Then Exit Function

        If UCase(vGroupAuthority) = UCase("ADMINISTRATOR") Then
            vpSecLock = True
            vpSecVisible = True
            Exit Function
        End If
        Dim drAuthority As SqlDataReader, conn As New SqlConnection, strSql As String
        Try
            strSql = "SELECT * FROM m05GrpAuth_LockFeatures WHERE GroupAuthority = '" & cls00Regional.String_Filter(vGroupAuthority) & "' and  Module='" & cls00Regional.String_Filter(vModule) & "'  and ScreenNo='" & cls00Regional.String_Filter(vScreenNo) & "' and ControlName='" & cls00Regional.String_Filter(vControlName) & "'  "
            cls00Connection.SqlConnect(conn, vpConnStr)
            drAuthority = cls00Connection.getDataReader(strSql, conn)

            If drAuthority Is Nothing = True Then
                vpSecLock = False
                vpSecVisible = False
                Exit Function
            Else
                vpSecFieldName = cls00Regional.Nothing_toString(drAuthority.GetValue(drAuthority.GetOrdinal("FieldName")))
                vpSecFieldNameDefine = cls00Regional.Nothing_toString(drAuthority.GetValue(drAuthority.GetOrdinal("FieldNameDefine")))
                If UCase(vGroupAuthority) <> UCase("ADMINISTRATOR") Then
                    vpSecLock = IIf(cls00Regional.Nothing_toString(drAuthority.GetValue(drAuthority.GetOrdinal("Lock"))) = "", False, cls00Regional.Nothing_toString(drAuthority.GetValue(drAuthority.GetOrdinal("Lock"))))
                    vpSecVisible = IIf(cls00Regional.Nothing_toString(drAuthority.GetValue(drAuthority.GetOrdinal("Visible"))) = "", False, cls00Regional.Nothing_toString(drAuthority.GetValue(drAuthority.GetOrdinal("Visible"))))
                End If
            End If
        Catch ex As Exception
            Throw New Exception(ex.Message)
        Finally
            If drAuthority Is Nothing = True Then
            Else
                drAuthority.Close()
            End If
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
            conn.Dispose()
        End Try
    End Function


    Public Function GrpAuth_Features_ADD_UPDATE(ByVal vGroupAuthority As String, ByVal vModule As String, ByVal vScreenNo As String, ByVal vControlName As String) As Boolean
        GrpAuth_Features_ADD_UPDATE = False
        If vGroupAuthority = "" Or vModule = "" Or vScreenNo = "" Or vControlName = "" Then Exit Function
        Dim drAuthority As SqlDataReader, conn As New SqlConnection, strSql As String
        strSql = "SELECT * FROM m05GrpAuth_LockFeatures WHERE GroupAuthority = '" & cls00Regional.String_Filter(vGroupAuthority) & "' and  Module='" & cls00Regional.String_Filter(vModule) & "'  and ScreenNo='" & cls00Regional.String_Filter(vScreenNo) & "' and ControlName='" & cls00Regional.String_Filter(vControlName) & "'  "
        'cls00Connection.SqlConnect(conn, vpConnStr)
        'drAuthority = cls00Connection.getDataReader(strSql, conn)
        Dim dsAuthority = cls00Connection.getDataSet(strSql)
        Dim intSqlCode As Integer = 0
        If RowCount(dsAuthority) > 0 Then
            intSqlCode = Val(cls00Regional.Nothing_toString(GetDsValue(dsAuthority, "Code")))
        Else
            intSqlCode = cls00Common.InitSqlCode("m05GrpAuth_LockFeatures", "LastAddEditStaff", "EntryStaff", vpStaffId, vpConnStr)
        End If

        ' Establish Connection
        Dim connU As New SqlConnection(vpConnStr)

        Try

            Dim strSqlU As String = " UPDATE m05GrpAuth_LockFeatures SET " &
                                    " GroupAuthority=@txtGroupAuthority," &
                                    " Module=@txtModule," &
                                    " ScreenNo=@txtScreenNo," &
                                    " ControlName =@txtControlName  ," &
                                    " FieldName =@txtFieldName  ," &
                                    " FieldNameDefine =@txtFieldNameDefine  ," &
                                    " Lock =@txtLock  ," &
                                    " Visible =@txtVisible  ," &
                                    " StaffID =@txtStaffID  ," &
                                    " EntryStaff=@txtEntryStaff, " &
                                    " EntryDate=@txtEntryDate, " &
                                    " LastAddEditStaff=@txtLastAddEditStaff, " &
                                    " LastAddEditDate=@txtLastADDEditDate " &
                                    " WHERE Code =@Code "

            connU.Open()

            ' Create SQL Command
            Dim MyCommand As SqlCommand = connU.CreateCommand()
            MyCommand.CommandText = strSqlU

            ' Add Parameter  
            MyCommand.Parameters.Add(New SqlParameter("@txtGroupAuthority", SqlDbType.NVarChar)).Value = vGroupAuthority
            MyCommand.Parameters.Add(New SqlParameter("@txtModule", SqlDbType.NVarChar)).Value = vModule
            MyCommand.Parameters.Add(New SqlParameter("@txtScreenNo", SqlDbType.NVarChar)).Value = vScreenNo
            MyCommand.Parameters.Add(New SqlParameter("@txtControlName", SqlDbType.NVarChar)).Value = vControlName
            MyCommand.Parameters.Add(New SqlParameter("@txtFieldName", SqlDbType.NVarChar)).Value = vpSecFieldName
            MyCommand.Parameters.Add(New SqlParameter("@txtFieldNameDefine", SqlDbType.NVarChar)).Value = vpSecFieldNameDefine
            MyCommand.Parameters.Add(New SqlParameter("@txtLock", SqlDbType.Bit)).Value = IIf(vpSecLock, 1, 0)
            MyCommand.Parameters.Add(New SqlParameter("@txtVisible", SqlDbType.Bit)).Value = IIf(vpSecVisible, 1, 0)
            MyCommand.Parameters.Add(New SqlParameter("@txtStaffID", SqlDbType.NVarChar)).Value = vpStaffId
            MyCommand.Parameters.Add(New SqlParameter("@txtEntryStaff", SqlDbType.NVarChar)).Value = vpStaffId
            MyCommand.Parameters.Add(New SqlParameter("@txtEntryDate ", SqlDbType.DateTime)).Value = Now
            MyCommand.Parameters.Add(New SqlParameter("@txtLastAddEditStaff", SqlDbType.NVarChar)).Value = vpStaffId
            MyCommand.Parameters.Add(New SqlParameter("@txtLastAddEditDate ", SqlDbType.DateTime)).Value = Now
            MyCommand.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal)).Value = intSqlCode
            ' Execute SQL Query
            MyCommand.ExecuteNonQuery()


        Catch ex As Exception
            MsgBox("<z05GroupAuthority.GrpAuth_Features_ADD_UPDATE> " & ex.Message)
        Finally
            ' Close Connection
            If (connU.State = ConnectionState.Open) Then
                connU.Close()
            End If
            connU.Dispose()
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
            conn.Dispose()
            dsAuthority.Clear()
            dsAuthority.Dispose()
        End Try
        GrpAuth_Features_ADD_UPDATE = True
        Call cls00Regional.ClearAll_IndividualGrpAuth()
        'drAuthority.Close()
        'conn.Close()
        'conn.Dispose()

    End Function
#End Region
End Class
