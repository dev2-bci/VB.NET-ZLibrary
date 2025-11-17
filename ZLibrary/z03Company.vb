Option Explicit On

Imports System.Data.SqlClient

Public Class z03Company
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


    Public Function CompanyId_Exist(ByVal vCompany As String) As Boolean
        Dim vpDs03CompanySel As New DataSet

        CompanyId_Exist = False
        Try
            vpDs03CompanySel = cls00Connection.getDataSet("SELECT * FROM m03Company WHERE ID = '" & cls00Regional.String_Filter(vCompany) & "'", vpConnStr)

            If vpDs03CompanySel.Tables(0).Rows.Count <= 0 Then
                vpSearchItem1 = ""
                CompanyId_Exist = False
            Else
                vpSearchItem1 = vpDs03CompanySel.Tables(0).Rows(0)!Name.ToString
                CompanyId_Exist = True
            End If

            vpDs03CompanySel.Clear()
            vpDs03CompanySel.Dispose()
        Catch ex As Exception
            MsgBox("<z03Company.CompanyId_Exist> " & ex.Message)
        End Try
    End Function

    Function CompanyBranchId_Exist(ByVal vCompany As String, ByVal vBranch As String) As Boolean
        Dim vpDs03CompanyBranchSel As New DataSet
        CompanyBranchId_Exist = False
        Try
            vpDs03CompanyBranchSel = cls00Connection.getDataSet("SELECT * FROM m03CompanyBranch WHERE CompanyId = '" & cls00Regional.String_Filter(vCompany) & "'" & _
                            " AND BranchId = '" & cls00Regional.String_Filter(vBranch) & "'", vpConnStr)

            If vpDs03CompanyBranchSel.Tables(0).Rows.Count <= 0 Then
                CompanyBranchId_Exist = False
            Else
                CompanyBranchId_Exist = True
            End If
            vpDs03CompanyBranchSel.Clear()
            vpDs03CompanyBranchSel.Dispose()
        Catch ex As Exception
            MsgBox("<z03Company.CompanyBranchId_Exist> " & ex.Message)
        End Try
    End Function

    Function m03CompanyBranch_Exist(ByVal vCompany As String) As Boolean
        Try
            Dim vpDs03CompanyBranchSel As New DataSet

            vpDs03CompanyBranchSel = cls00Connection.getDataSet("SELECT * FROM m03CompanyBranch WHERE CompanyId = '" & cls00Regional.String_Filter(vCompany) & "'" & _
                            " AND BranchId <> '' ", vpConnStr)

            If vpDs03CompanyBranchSel.Tables(0).Rows.Count <= 0 Then
                m03CompanyBranch_Exist = False
            Else
                m03CompanyBranch_Exist = True
            End If

            vpDs03CompanyBranchSel.Clear()
            vpDs03CompanyBranchSel.Dispose()

        Catch ex As Exception
            MsgBox("<z03Company.m03CompanyBranch_Exist> " & ex.Message)
            m03CompanyBranch_Exist = False
        End Try
    End Function

    Function Cust_ARBal(ByVal vContactType As String, ByVal vCustId As String, ByVal vDayMonth As String) As Object
        Dim dblBalance(14) As Double
        Dim i As Integer
        Dim strSql As String
        Dim strSql1 As String
        Dim dsTemp As DataSet = Nothing

        Try
            ' Balance Amount
            strSql = "SELECT SUM(ValueBase+GstBase-ReceiptBase-CreditBase) AS Bal FROM m02Sales " &
                    "WHERE PostStatus <> 'V' AND ContactType = '" & vContactType & "' AND CustCode = '" & vCustId & "' "
            If vDayMonth = "MONTH" Then
                For i = 0 To 6
                    If i = 0 Then 'Curr 30 days
                        strSql1 = "AND Month(SalesDate) = " & Today.Month & " And Year(SalesDate) =" & Today.Year
                    ElseIf i = 5 Then '>150 days
                        strSql1 = "AND ( (Month(SalesDate) = Month(DATEADD(m, -" & i & ", GetDate() )) And Year(SalesDate) =Year(DATEADD(m, -" & i & ",GetDate() ))) Or SalesDate < DATEADD(m, -" & i & ", GetDate() )  )"
                    ElseIf i <> 6 Then '30-60, 60-90, 90-120, 120-150
                        strSql1 = "AND Month(SalesDate) = Month(DATEADD(m, -" & i & ", GetDate() )) And Year(SalesDate) =Year(DATEADD(m, -" & i & ", GetDate() ))"
                    Else 'Total
                        strSql1 = ""
                    End If

                    dsTemp = cls00Connection.getDataSet(strSql & strSql1, vpConnStr)
                    If dsTemp.Tables(0).Rows.Count < 1 Then
                        dblBalance(i) = 0
                    Else
                        dblBalance(i) = Val(dsTemp.Tables(0).Rows(0)!Bal & "")
                    End If
                Next i
            Else
                For i = 0 To 6
                    If i = 0 Then ' Curr 30 days
                        strSql1 = "AND SalesDate >= DATEADD(d, -" & (i + 1) * 30 & ", CONVERT(DATETIME, '" & Today & " 00:00:00', 103)) "
                    ElseIf i = 5 Then ' >150 days
                        strSql1 = "AND SalesDate < DATEADD(d, -" & i * 30 & ", CONVERT(DATETIME, '" & Today & " 11:59:59', 103)) "
                    ElseIf i <> 6 Then ' 30-60, 60-90, 90-120, 120-150  
                        strSql1 = "AND SalesDate >= DATEADD(d, -" & (i + 1) * 30 & ", CONVERT(DATETIME, '" & Today & " 00:00:00', 103)) " _
                        & "AND SalesDate < DATEADD(d, -" & i * 30 & ", CONVERT(DATETIME, '" & Today & " 11:59:59', 103)) "
                    Else ' Total
                        strSql1 = ""
                    End If

                    dsTemp = cls00Connection.getDataSet(strSql & strSql1, vpConnStr)
                    If dsTemp.Tables(0).Rows.Count < 1 Then
                        dblBalance(i) = 0
                    Else
                        dblBalance(i) = Val(dsTemp.Tables(0).Rows(0)!Bal & "")
                    End If
                Next i
            End If

            ' Value Base
            strSql = "SELECT SUM(ValueBase) AS Bal FROM m02Sales " &
                    "WHERE PostStatus <> 'V' AND ContactType = '" & vContactType & "' AND CustCode = '" & vCustId & "' "

            If vDayMonth = "MONTH" Then
                For i = 0 To 6
                    If i = 0 Then 'Curr 30 days
                        strSql1 = "AND Month(SalesDate) = " & Today.Month & " And Year(SalesDate) =" & Today.Year
                    ElseIf i = 5 Then '>150 days
                        strSql1 = "AND ( (Month(SalesDate) = Month(DATEADD(m, -" & i & ", GetDate() )) And Year(SalesDate) =Year(DATEADD(m, -" & i & ",GetDate() ))) Or SalesDate < DATEADD(m, -" & i & ", GetDate() )  )"
                    ElseIf i <> 6 Then '30-60, 60-90, 90-120, 120-150
                        strSql1 = "AND Month(SalesDate) = Month(DATEADD(m, -" & i & ", GetDate() )) And Year(SalesDate) =Year(DATEADD(m, -" & i & ", GetDate() ))"
                    Else 'Total
                        strSql1 = ""
                    End If

                    dsTemp = cls00Connection.getDataSet(strSql & strSql1, vpConnStr)
                    If dsTemp.Tables(0).Rows.Count < 1 Then
                        dblBalance(i + 7) = 0
                    Else
                        dblBalance(i + 7) = Val(dsTemp.Tables(0).Rows(0)!Bal & "")
                    End If
                Next i
            Else
                For i = 0 To 6
                    If i = 0 Then ' Curr 30 days
                        strSql1 = "AND SalesDate >= DATEADD(d, -" & (i + 1) * 30 & ", CONVERT(DATETIME, '" & Today & " 00:00:00', 103)) "
                    ElseIf i = 5 Then ' >150 days
                        strSql1 = "AND SalesDate < DATEADD(d, -" & i * 30 & ", CONVERT(DATETIME, '" & Today & " 11:59:59', 103)) "
                    ElseIf i <> 6 Then ' 30-60, 60-90, 90-120, 120-150  
                        strSql1 = "AND SalesDate >= DATEADD(d, -" & (i + 1) * 30 & ", CONVERT(DATETIME, '" & Today & " 00:00:00', 103)) " _
                            & "AND SalesDate < DATEADD(d, -" & i * 30 & ", CONVERT(DATETIME, '" & Today & " 11:59:59', 103)) "
                    Else ' Total
                        strSql1 = ""
                    End If

                    dsTemp = cls00Connection.getDataSet(strSql & strSql1, vpConnStr)
                    If dsTemp.Tables(0).Rows.Count < 1 Then
                        dblBalance(i + 7) = 0
                    Else
                        dblBalance(i + 7) = Val(dsTemp.Tables(0).Rows(0)!Bal & "")
                    End If
                Next i
            End If

        Catch ex As Exception
            MsgBox("<z03Company.Cust_ARBal> " & ex.Message)
        End Try

        Cust_ARBal = dblBalance
    End Function

    Function Cust_ARBal_Original(ByVal vContactType As String, ByVal vCustId As String) As Object
        Dim dblBalance(12) As Double
        Dim i As Integer
        Dim strSql As String
        Dim strSql1 As String
        Dim dsTemp As DataSet

        Try
            'Balance Amount
            strSql = "Select Sum(ValueOriginal+GstOriginal-ReceiptOriginal-CreditOriginal) AS Bal FROM m02Sales " &
                    "WHERE PostStatus <> 'V' AND ContactType = '" & vContactType & "' AND CustCode = '" & vCustId & "' "

            For i = 0 To 5
                If i = 0 Then 'Curr 30 days
                    strSql1 = "AND SalesDate >= DATEADD(d, -" & (i + 1) * 30 & ", CONVERT(DATETIME, '" & Today & " 00:00:00', 103)) "
                ElseIf i = 4 Then '>120 days
                    strSql1 = "AND SalesDate < DATEADD(d, -" & i * 30 & ", CONVERT(DATETIME, '" & Today & " 11:59:59', 103)) "
                ElseIf i <> 5 Then '30-60, 60-90, 90-120
                    strSql1 = "AND SalesDate >= DATEADD(d, -" & (i + 1) * 30 & ", CONVERT(DATETIME, '" & Today & " 00:00:00', 103)) " _
                        & "AND SalesDate < DATEADD(d, -" & i * 30 & ", CONVERT(DATETIME, '" & Today & " 11:59:59', 103)) "
                Else ' Total
                    strSql1 = ""
                End If

                dsTemp = cls00Connection.getDataSet(strSql & strSql1, vpConnStr)
                If dsTemp.Tables(0).Rows.Count < 1 Then
                    dblBalance(i) = 0
                Else
                    dblBalance(i) = Val(dsTemp.Tables(0).Rows(0)!Bal & "")
                End If
            Next i

            'Value Original
            strSql = "Select Sum(ValueOriginal) AS Bal FROM m02Sales " &
                    "WHERE PostStatus <> 'V' AND ContactType = '" & vContactType & "' AND CustCode = '" & vCustId & "' "

            For i = 0 To 5
                If i = 0 Then 'Curr 30 days
                    strSql1 = "AND SalesDate >= DATEADD(d, -" & (i + 1) * 30 & ", CONVERT(DATETIME, '" & Today & " 00:00:00', 103)) "
                ElseIf i = 4 Then '>120 days
                    strSql1 = "AND SalesDate < DATEADD(d, -" & i * 30 & ", CONVERT(DATETIME, '" & Today & " 11:59:59', 103)) "
                ElseIf i <> 5 Then '30-60, 60-90, 90-120
                    strSql1 = "AND SalesDate >= DATEADD(d, -" & (i + 1) * 30 & ", CONVERT(DATETIME, '" & Today & " 00:00:00', 103)) " _
                        & "AND SalesDate < DATEADD(d, -" & i * 30 & ", CONVERT(DATETIME, '" & Today & " 11:59:59', 103)) "
                Else 'Total
                    strSql1 = ""
                End If

                dsTemp = cls00Connection.getDataSet(strSql & strSql1, vpConnStr)
                If dsTemp.Tables(0).Rows.Count < 1 Then
                    dblBalance(i + 6) = 0
                Else
                    dblBalance(i + 6) = Val(dsTemp.Tables(0).Rows(0)!Bal & "")
                End If
            Next i
        Catch ex As Exception
            MsgBox("<z03Company.Cust_ARBal_Original> " & ex.Message)
        End Try

        Cust_ARBal_Original = dblBalance
    End Function

    Function Cust_APBal(ByVal vContactType As String, ByVal vCustId As String, ByVal vDayMonth As String) As Object
        Dim dblBalance(14) As Double
        Dim i As Integer
        Dim strSql As String
        Dim strSql1 As String
        Dim dsTemp As DataSet

        Try
            'Balance Amount
            strSql = "SELECT SUM(ValueBase+GstBase-PaymentBase-DebitBase) AS Bal FROM m02Payable " _
                    & "WHERE PostStatus <> 'V' AND ContactType = '" & vContactType & "' AND CustCode = '" & vCustId & "' "
            If vDayMonth = "MONTH" Then
                For i = 0 To 6
                    If i = 0 Then 'Curr 30 days
                        strSql1 = "AND Month(SalesDate) = " & Today.Month & " And Year(SalesDate) =" & Today.Year
                    ElseIf i = 5 Then '>150 days
                        strSql1 = "AND ( (Month(SalesDate) = Month(DATEADD(m, -" & i & ", GetDate() )) And Year(SalesDate) =Year(DATEADD(m, -" & i & ",GetDate() ))) Or SalesDate < DATEADD(m, -" & i & ", GetDate() )  )"
                    ElseIf i <> 6 Then '30-60, 60-90, 90-120, 120-150
                        strSql1 = "AND Month(SalesDate) = Month(DATEADD(m, -" & i & ", GetDate() )) And Year(SalesDate) =Year(DATEADD(m, -" & i & ", GetDate() ))"
                    Else 'Total
                        strSql1 = ""
                    End If

                    dsTemp = cls00Connection.getDataSet(strSql & strSql1, vpConnStr)
                    If dsTemp.Tables(0).Rows.Count < 1 Then
                        dblBalance(i) = 0
                    Else
                        dblBalance(i) = Val(dsTemp.Tables(0).Rows(0)!Bal & "")
                    End If
                Next i

            Else
                For i = 0 To 6
                    If i = 0 Then 'Curr 30 days
                        strSql1 = "AND SalesDate >= DATEADD(d, -" & (i + 1) * 30 & ", CONVERT(DATETIME, '" & Today & " 00:00:00', 103)) "
                    ElseIf i = 5 Then '>150 days
                        strSql1 = "AND SalesDate < DATEADD(d, -" & i * 30 & ", CONVERT(DATETIME, '" & Today & " 11:59:59', 103)) "
                    ElseIf i <> 6 Then '30-60, 60-90, 90-120, 120-150
                        strSql1 = "AND SalesDate >= DATEADD(d, -" & (i + 1) * 30 & ", CONVERT(DATETIME, '" & Today & " 00:00:00', 103)) " _
                        & "AND SalesDate < DATEADD(d, -" & i * 30 & ", CONVERT(DATETIME, '" & Today & " 11:59:59', 103)) "
                    Else 'Total
                        strSql1 = ""
                    End If

                    dsTemp = cls00Connection.getDataSet(strSql & strSql1, vpConnStr)
                    If dsTemp.Tables(0).Rows.Count < 1 Then
                        dblBalance(i) = 0
                    Else
                        dblBalance(i) = Val(dsTemp.Tables(0).Rows(0)!Bal & "")
                    End If
                Next i
            End If

            'Value Base Amount
            strSql = "SELECT Sum(ValueBase) AS Bal FROM m02Payable " _
                    & "WHERE PostStatus <> 'V' AND ContactType = '" & vContactType & "' AND CustCode = '" & vCustId & "' "
            If vDayMonth = "MONTH" Then
                For i = 0 To 6
                    If i = 0 Then 'Curr 30 days
                        strSql1 = "AND Month(SalesDate) = " & Today.Month & " And Year(SalesDate) =" & Today.Year
                    ElseIf i = 5 Then '>150 days
                        strSql1 = "AND ( (Month(SalesDate) = Month(DATEADD(m, -" & i & ", GetDate() )) And Year(SalesDate) =Year(DATEADD(m, -" & i & ",GetDate() ))) Or SalesDate < DATEADD(m, -" & i & ", GetDate() )  )"
                    ElseIf i <> 6 Then '30-60, 60-90, 90-120, 120-150
                        strSql1 = "AND Month(SalesDate) = Month(DATEADD(m, -" & i & ", GetDate() )) And Year(SalesDate) =Year(DATEADD(m, -" & i & ", GetDate() ))"
                    Else 'Total
                        strSql1 = ""
                    End If

                    dsTemp = cls00Connection.getDataSet(strSql & strSql1, vpConnStr)
                    If dsTemp.Tables(0).Rows.Count < 1 Then
                        dblBalance(i + 7) = 0
                    Else
                        dblBalance(i + 7) = Val(dsTemp.Tables(0).Rows(0)!Bal & "")
                    End If
                Next i
            Else
                For i = 0 To 6
                    If i = 0 Then 'Curr 30 days
                        strSql1 = "AND SalesDate >= DATEADD(d, -" & (i + 1) * 30 & ", CONVERT(DATETIME, '" & Today & " 00:00:00', 103)) "
                    ElseIf i = 5 Then '>150 days
                        strSql1 = "AND SalesDate < DATEADD(d, -" & i * 30 & ", CONVERT(DATETIME, '" & Today & " 11:59:59', 103)) "
                    ElseIf i <> 6 Then '30-60, 60-90, 90-120, 120-150
                        strSql1 = "AND SalesDate >= DATEADD(d, -" & (i + 1) * 30 & ", CONVERT(DATETIME, '" & Today & " 00:00:00', 103)) " _
                            & "AND SalesDate < DATEADD(d, -" & i * 30 & ", CONVERT(DATETIME, '" & Today & " 11:59:59', 103)) "
                    Else 'Total
                        strSql1 = ""
                    End If

                    dsTemp = cls00Connection.getDataSet(strSql & strSql1, vpConnStr)
                    If dsTemp.Tables(0).Rows.Count < 1 Then
                        dblBalance(i + 7) = 0
                    Else
                        dblBalance(i + 7) = Val(dsTemp.Tables(0).Rows(0)!Bal & "")
                    End If
                Next i
            End If

        Catch ex As Exception
            MsgBox("<z03Company.Cust_APBal> " & ex.Message)
        End Try

        Cust_APBal = dblBalance
    End Function

    Function Cust_APBal_Original(ByVal vContactType As String, ByVal vCustId As String) As Object
        Dim vBal(12) As Double
        Dim i As Integer
        Dim strSql As String
        Dim strSql1 As String
        Dim dsTemp As DataSet

        Try
            'Balance Amount
            strSql = "SELECT Sum(ValueOriginal+GstOriginal-PaymentOriginal-DebitOriginal) AS Bal FROM m02Payable " &
                    "WHERE PostStatus <> 'V' AND ContactType = '" & vContactType & "' AND CustCode = '" & vCustId & "' "

            For i = 0 To 5
                If i = 0 Then 'Curr 30 days
                    strSql1 = "AND SalesDate >= DATEADD(d, -" & (i + 1) * 30 & ", CONVERT(DATETIME, '" & Today & " 00:00:00', 103)) "
                ElseIf i = 4 Then '>120 days
                    strSql1 = "AND SalesDate < DATEADD(d, -" & i * 30 & ", CONVERT(DATETIME, '" & Today & " 11:59:59', 103)) "
                ElseIf i <> 5 Then '30-60, 60-90, 90-120
                    strSql1 = "AND SalesDate >= DATEADD(d, -" & (i + 1) * 30 & ", CONVERT(DATETIME, '" & Today & " 00:00:00', 103)) " _
                        & "AND SalesDate < DATEADD(d, -" & i * 30 & ", CONVERT(DATETIME, '" & Today & " 11:59:59', 103)) "
                Else 'Total
                    strSql1 = ""
                End If

                dsTemp = cls00Connection.getDataSet(strSql & strSql1, vpConnStr)
                If dsTemp.Tables(0).Rows.Count < 1 Then
                    vBal(i) = 0
                Else
                    vBal(i) = Val(dsTemp.Tables(0).Rows(0)!Bal & "")
                End If
            Next i

            'Value Original Amount
            strSql = "SELECT Sum(ValueOriginal) as Bal FROM m02Payable " &
                    "WHERE PostStatus <> 'V' AND ContactType = '" & vContactType & "' AND CustCode = '" & vCustId & "' "

            For i = 0 To 5
                If i = 0 Then 'Curr 30 days
                    strSql1 = "AND SalesDate >= DATEADD(d, -" & (i + 1) * 30 & ", CONVERT(DATETIME, '" & Today & " 00:00:00', 103)) "
                ElseIf i = 4 Then '>120 days
                    strSql1 = "AND SalesDate < DATEADD(d, -" & i * 30 & ", CONVERT(DATETIME, '" & Today & " 11:59:59', 103)) "
                ElseIf i <> 5 Then '30-60, 60-90, 90-120
                    strSql1 = "AND SalesDate >= DATEADD(d, -" & (i + 1) * 30 & ", CONVERT(DATETIME, '" & Today & " 00:00:00', 103)) " _
                        & "AND SalesDate < DATEADD(d, -" & i * 30 & ", CONVERT(DATETIME, '" & Today & " 11:59:59', 103)) "
                Else 'Total
                    strSql1 = ""
                End If

                dsTemp = cls00Connection.getDataSet(strSql & strSql1, vpConnStr)
                If dsTemp.Tables(0).Rows.Count < 1 Then
                    vBal(i + 6) = 0
                Else
                    vBal(i + 6) = Val(dsTemp.Tables(0).Rows(0)!Bal & "")
                End If
            Next i
        Catch ex As Exception
            MsgBox("<z03Company.Cust_APBal_Original> " & ex.Message)
        End Try

        Cust_APBal_Original = vBal
    End Function

    Public Sub m03CompanyLedger_BringForward(ByVal vCustCode As String, ByRef vCalPeriod As String,
        ByVal vAPIN As Integer, ByVal vARIN As Integer, ByVal vDIST As Integer, ByVal vArMethod As String, ByVal vApMethod As String, ByVal vContactType As String)
        Call m03CompanyLedger_BringForward(vCustCode, vCustCode, vCalPeriod, vAPIN, vARIN, vDIST, vArMethod, vApMethod, vContactType)
    End Sub
    Public Sub m03CompanyLedger_BringForward(ByVal vCustCodeFrom As String, ByVal vCustCodeTo As String, ByRef vCalPeriod As String,
        ByVal vAPIN As Integer, ByVal vARIN As Integer, ByVal vDIST As Integer, ByVal vArMethod As String, ByVal vApMethod As String, ByVal vContactType As String)

        Dim LSsqlA As String = "", LSsql As String = "", LSsqlAcc As String = "",
            LSperiod As String, LNyear As Integer, LNmonth As Integer
        Dim LSdocDate As String
        Dim LSapar As String

        If vAPIN = 1 And vARIN = 1 Then
            LSapar = "APAR"
        ElseIf vAPIN = 1 And vARIN = 0 Then
            LSapar = "APIN"
        ElseIf vAPIN = 0 And vARIN = 1 Then
            LSapar = "ARIN"
        Else
            Exit Sub
        End If

        If vCalPeriod = "" Then Exit Sub
        If Len(vCalPeriod) <> 6 Then Exit Sub

        LNyear = Val(Left(vCalPeriod, 4))
        LNmonth = Val(Right(vCalPeriod, 2))


        'Get Last Doc Date
        LSdocDate = CDate("01/" & LNmonth & "/" & LNyear).AddDays(-1)


        'Get Last Period
        LNmonth = LNmonth - 1
        If LNmonth < 1 Then
            LNmonth = LNmonth + 12
            LNyear = LNyear - 1
        End If
        LSperiod = LNyear & Format(LNmonth, "00")
        vCalPeriod = LSperiod


        If vContactType <> "" Then
            LSsqlA = LSsqlA & " AND B.ContactType = '" & cls00Regional.String_Filter(vContactType) & "' "
            LSsql = LSsql & "  AND ContactType = '" & cls00Regional.String_Filter(vContactType) & "' "
            LSsqlAcc = LSsqlAcc & " AND ContactTypeAcc = '" & cls00Regional.String_Filter(vContactType) & "' "
        End If

        If LSperiod <> "" Then
            LSsqlA = LSsqlA & " AND A.CalendarPeriod <= '" & cls00Regional.String_Filter(LSperiod) & "' "
            LSsql = LSsql & " AND CalendarPeriod <= '" & cls00Regional.String_Filter(LSperiod) & "' "
            LSsqlAcc = LSsqlAcc & " AND CalendarPeriod <= '" & cls00Regional.String_Filter(LSperiod) & "' "
        End If

        If Not vCustCodeFrom.Equals(String.Empty) Then
            LSsqlA = LSsqlA & " AND B.CustCode>='" & cls00Regional.String_Filter(vCustCodeFrom) & "' "
            LSsql = LSsql & "  AND CustCode>= '" & cls00Regional.String_Filter(vCustCodeFrom) & "' "
            LSsqlAcc = LSsqlAcc & " AND CustomerCodeAcc>='" & cls00Regional.String_Filter(vCustCodeFrom) & "' "
        End If

        If Not vCustCodeTo.Equals(String.Empty) Then
            LSsqlA = LSsqlA & " AND B.CustCode<='" & cls00Regional.String_Filter(vCustCodeFrom) & "' "
            LSsql = LSsql & "  AND CustCode<= '" & cls00Regional.String_Filter(vCustCodeFrom) & "' "
            LSsqlAcc = LSsqlAcc & " AND CustomerCodeAcc<= '" & cls00Regional.String_Filter(vCustCodeFrom) & "' "
        End If

        LSperiod = LSperiod & " <= "

        Dim strSql As String = ""

        If LSapar <> "APAR" Then                        'AP or AR
            strSql = "SELECT SUM(B.DebitBase-B.CreditBase) As DEBIT, 0 As Credit, SUM(B.DebitOriginal-B.CreditOriginal) As DEBITO, 0 As CreditO, CustCode As CustCode " &
                " FROM m02Jrnv A,m02JrnvDet B WHERE A.VoucherNumber=B.VoucherNumber AND A.PostStatus = 'P' AND B.Sub = '" & LSapar & "' " & LSsqlA &
                " AND B.Sub <> 'APLD' AND B.Sub <> 'ARLD' GROUP BY CustCode "
        Else                                            'Both
            strSql = "SELECT SUM(B.DebitBase-B.CreditBase) As DEBIT, 0 As Credit, SUM(B.DebitOriginal-B.CreditOriginal) As DEBITO, 0 As CreditO, CustCode As CustCode " &
                " FROM m02Jrnv A,m02JrnvDet B WHERE A.VoucherNumber=B.VoucherNumber AND A.PostStatus = 'P' " & LSsqlA &
                " AND B.Sub <> 'APLD' AND B.Sub <> 'ARLD' GROUP BY CustCode "
        End If

        If LSapar = "APAR" Or LSapar = "ARIN" Then      'Include AR

            strSql = strSql & "
                UNION ALL
                SELECT SUM(AppliedBase) as DEBIT, 0 As Credit, SUM(AppliedOriginal) as DEBITO, 0 As CreditO, CustCode As CustCode FROM m02Sales WHERE PostStatus = 'P' " & LSsql & " GROUP BY CustCode "
            If vArMethod <> "LO" Then                   'Ledger Offset
                '            If vppCurrMulti = "Y" Then              'Mulit Currency
                If vDIST = 1 Then
                    strSql = strSql & "
                            UNION ALL
                            Select SUM(-B.AppliedBase) As DEBIT, 0 As Credit, 0 As DEBITO, 0 As CreditO ,CustomerCodeAcc As CustCode
                            FROM m02Recv A, m02RecvDet B WHERE A.VoucherNumber=B.VoucherNumber And (B.SubCode='ARIN' OR B.SubCode='AREX' or B.SubCode='DIST') 
                            AND A.PostStatus = 'P' " & LSsqlAcc & " GROUP BY CustomerCodeAcc "

                    strSql = strSql & "
                            UNION ALL
                            Select 0 As DEBIT, 0 As Credit, SUM(-B.AppliedOriginal) As DEBITO, 0 As CreditO ,CustomerCodeAcc As CustCode
                            FROM m02Recv A, m02RecvDet B WHERE A.VoucherNumber=B.VoucherNumber And (B.SubCode='ARIN' or B.SubCode='DIST') 
                            AND A.PostStatus = 'P' " & LSsqlAcc & " GROUP BY CustomerCodeAcc "
                Else
                    strSql = strSql & "
                            UNION ALL
                            Select SUM(-B.AppliedBase) As DEBIT, 0 As Credit, 0 As DEBITO, 0 As CreditO ,CustomerCodeAcc As CustCode
                            FROM m02Recv A, m02RecvDet B WHERE A.VoucherNumber=B.VoucherNumber And (B.SubCode='ARIN' OR B.SubCode='AREX') 
                            AND A.PostStatus = 'P' " & LSsqlAcc & " GROUP BY CustomerCodeAcc "

                    strSql = strSql & "
                            UNION ALL
                            Select 0 As DEBIT, 0 As Credit, SUM(-B.AppliedOriginal) As DEBITO, 0 As CreditO ,CustomerCodeAcc As CustCode
                            FROM m02Recv A, m02RecvDet B WHERE A.VoucherNumber=B.VoucherNumber And B.SubCode='ARIN' 
                            AND A.PostStatus = 'P' " & LSsqlAcc & " GROUP BY CustomerCodeAcc "
                End If
            End If
        End If

        If LSapar = "APAR" Or LSapar = "APIN" Then      'Include AP
            strSql = strSql & "
                            UNION ALL
                            Select SUM(-AppliedBase) As DEBIT, 0 As Credit, SUM(-AppliedOriginal) As DEBITO, 0 As CreditO ,CustCode As CustCode
                            FROM m02Payable WHERE PostStatus = 'P' " & LSsql & " GROUP BY CustCode "

            If vApMethod <> "LO" Then                   'Ledger Offset
                If vDIST = 1 Then
                    strSql = strSql & "
                            UNION ALL
                            Select SUM(B.AppliedBase) As DEBIT, 0 As Credit, SUM(B.AppliedOriginal) As DEBITO, 0 As CreditO ,CustomerCodeAcc As CustCode
                            FROM m02Payv A ,m02Payvdet B WHERE A.VoucherNumber=B.VoucherNumber and (B.SubCode='APIN' or B.SubCode='DIST') AND A.PostStatus = 'P' " & LSsqlAcc & " GROUP BY CustomerCodeAcc "
                Else
                    strSql = strSql & "
                            UNION ALL
                            Select SUM(B.AppliedBase) As DEBIT, 0 As Credit, SUM(B.AppliedOriginal) As DEBITO, 0 As CreditO ,CustomerCodeAcc As CustCode
                            FROM m02Payv A ,m02Payvdet B WHERE A.VoucherNumber=B.VoucherNumber and B.SubCode='APIN' AND A.PostStatus = 'P' " & LSsqlAcc & " GROUP BY CustomerCodeAcc "
                End If
            End If
        End If

        strSql = "(" & strSql & ") As Summary"

        cls00Connection.UpdateData("INSERT INTO m03CompanyLedger(DocDate,CalendarPeriod,CustCode,APAR,Debit,Credit,DebitO,CreditO) " &
            "SELECT CONVERT(DateTime,'" & LSdocDate & "',103),'" & cls00Regional.String_Filter(LSperiod) & "',CustCode,'" & LSapar & "',SUM(DEBIT),0,SUM(DEBITO),0 FROM " & strSql & " GROUP BY CustCode", vpConnStr)
    End Sub

    Public Sub pViewSalesDetail()
        vpSearchItem1 = "SELECT m02SalesDet.*, m02Sales.SalesDate,m02Sales.CustName,m02Sales.PostStatus,m02Sales.StaffCode From m02SalesDet,m02Sales WHERE " & _
            "m02SalesDet.VoucherNumber=m02Sales.VoucherNumber "
    End Sub

    Function PersonOrCompanyPrice(ByVal pContactType As String, ByVal pCustCode As String) As Double
        Try

            Dim LRsDiscount As New DataSet, DiscountSQL As String
            PersonOrCompanyPrice = 0
            Select Case pContactType
                Case "COMPANY"
                    DiscountSQL = "SELECT DiscountPct FROM m03Company WHERE  id = '" & cls00Regional.String_Filter(pCustCode) & "'"
                    LRsDiscount = cls00Connection.getDataSet(DiscountSQL)
                    If RowCount(LRsDiscount) > 0 Then
                        PersonOrCompanyPrice = Val(GetDsValue(LRsDiscount, "DiscountPct"))
                    End If
                    LRsDiscount.Clear() : LRsDiscount.Dispose()
                Case "PERSON"
                    'js
                    'PersonOrCompanyPrice = 0
                    DiscountSQL = "SELECT DiscountPct FROM m03Person WHERE  id = '" & cls00Regional.String_Filter(pCustCode) & "'"
                    LRsDiscount = cls00Connection.getDataSet(DiscountSQL)
                    If RowCount(LRsDiscount) > 0 Then
                        PersonOrCompanyPrice = Val(GetDsValue(LRsDiscount, "DiscountPct"))
                    End If
                    LRsDiscount.Clear() : LRsDiscount.Dispose()
                Case "MEMBER"
                    'DiscountSQL = "SELECT DiscountPct FROM m18Member WHERE  id = '" & cls00Regional.String_Filter(pCustCode) & "'"
                    'LRsDiscount = cls00Connection.getDataSet(DiscountSQL)
                    'If RowCount(LRsDiscount) > 0 Then
                    '    PersonOrCompanyPrice = Val(GetDsValue(LRsDiscount, "DiscPct"))
                    'End If
                    'LRsDiscount.Clear() : LRsDiscount.Dispose()
                    PersonOrCompanyPrice = 0
            End Select
        Catch ex As Exception
            PersonOrCompanyPrice = 0
            MsgBox("<z03Company.PersonOrCompanyPrice> " & ex.Message)
        End Try
    End Function

    Function Company_PriceGroup(ByVal vCompany As String) As String
        Try
            Dim vpRs03CompanySel As New DataSet
            Company_PriceGroup = ""

            vpRs03CompanySel = cls00Connection.getDataSet("SELECT * FROM m03Company WHERE ID = '" & cls00Regional.String_Filter(vCompany) & "'")

            If RowCount(vpRs03CompanySel) > 0 Then
                Company_PriceGroup = GetDsValue(vpRs03CompanySel, "PriceGroup")
            End If
            vpRs03CompanySel.Clear()
            vpRs03CompanySel.Dispose()

        Catch ex As Exception
            Company_PriceGroup = ""
            MsgBox("<z03Company.PersonOrCompanyPrice> " & ex.Message)
        End Try
    End Function
    Function Company_SoPriceGroup(ByVal vCompany As String) As String
        Try
            Dim vpRs03CompanySel As New DataSet
            Company_SoPriceGroup = ""

            vpRs03CompanySel = cls00Connection.getDataSet("SELECT * FROM m03Company WHERE ID = '" & cls00Regional.String_Filter(vCompany) & "'")

            If RowCount(vpRs03CompanySel) > 0 Then
                Company_SoPriceGroup = GetDsValue(vpRs03CompanySel, "SoPriceGroup")
            End If
            vpRs03CompanySel.Clear()
            vpRs03CompanySel.Dispose()

        Catch ex As Exception
            Company_SoPriceGroup = ""
            MsgBox("<z03Company.PersonOrCompanySoPrice> " & ex.Message)
        End Try
    End Function

    Public Function GetInChargeID(ByVal vCompany As String) As String
        GetInChargeID = ""
        Try
            Dim strsql = "SELECT * FROM m03Company WHERE Id = '" & vCompany & "' "
            Dim dsTemp As DataSet = cls00Connection.getDataSet(strsql, vpConnStr)

            If RowCount(dsTemp) > 0 Then
                GetInChargeID = GetDsValue(dsTemp, "Salesman")
            End If
        Catch ex As Exception
            MsgBox("<z03Company.GetInChargeID> " & ex.Message)
        End Try
    End Function
    Public Function GetArCurrency(ByVal vCompany As String) As String
        GetArCurrency = ""
        Try
            Dim strsql = "SELECT * FROM m03Company WHERE Id = '" & cls00Regional.String_Filter(vCompany) & "' "
            Using dsTemp As DataSet = cls00Connection.getDataSet(strsql, vpConnStr)
                If RowCount(dsTemp) > 0 Then
                    GetArCurrency = GetDsValue(dsTemp, "ArCurrency")
                End If
            End Using
        Catch ex As Exception
            MsgBox("<z03Company.GetArCurrency> " & ex.Message)
        End Try
    End Function

    Public Function GetCompanyName(ByVal vCompany As String) As String
        GetCompanyName = ""
        Try
            Dim strsql = "SELECT * FROM m03Company WHERE Id = '" & vCompany & "' "
            Dim dsTemp As DataSet = cls00Connection.getDataSet(strsql, vpConnStr)

            If RowCount(dsTemp) > 0 Then
                GetCompanyName = GetDsValue(dsTemp, "Name")
            End If
        Catch ex As Exception
            MsgBox("<z03Company.GetCompanyName> " & ex.Message)
        End Try
    End Function

    Public Function AddCompanyToSubcompany(ByVal pCode As Decimal) As Boolean
        AddCompanyToSubcompany = False
        Try
            Dim sqlField As String = GetDsValue(cls00Connection.getDataSet("select stuff((select ',' + COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'm03Company' AND COLUMN_NAME Not In ('Code','EntryStaff','EntryDate','LastAddEditStaff','LastAddEditDate') for xml path('')), 1, 1, '') AS FieldName"), "FieldName")
            Dim ContactSyncCompanyNo = cls00Common.pGetFiledValue("m03ContactsSetup", "ContactSyncCompanyNo", "1", "1", vpConnStr)
            Dim arryCompanyNo As String() = ContactSyncCompanyNo.Split(",")
            Dim code As Decimal = 0
            arryCompanyNo = Split(Join(arryCompanyNo, ","), ",")
            For Each companyNo As String In arryCompanyNo
                If companyNo = "" Then Continue For
                cls00Connection.setConnStr(vpSqlServer, companyNo)

                cls00Connection.UpdateData("Insert Into m03Company(" & sqlField & ",EntryStaff,EntryDate,LastAddEditStaff,LastAddEditDate) 
                                            Select " & sqlField & ", '" & cls00Regional.String_Filter(vpStaffId) & "', GETDATE(),'" & cls00Regional.String_Filter(vpStaffId) & "',GETDATE() From " & vpSqlDatabase & ".dbo.m03Company Where code = " & pCode, vpConnStrComp)

                Using ds As DataSet = cls00Connection.getDataSet("Select ID from " & vpSqlDatabase & ".dbo.m03Company Where code = " & pCode, vpConnStr)
                    code = Val(cls00Common.pGetFiledValue("m03Company", "Code", "ID", GetDsValue(ds, "ID"), vpConnStrComp))
                End Using
                Call Z03Contacts.m03CompanySync(code, vpConnStrComp)
            Next
            AddCompanyToSubcompany = True
            cls00Connection.setConnStr(vpSqlServer, vpCompanyNo)
        Catch ex As Exception
            MsgBox("<f03CompanyEdit.pSqlAddRecord> " & ex.Message)
        End Try
    End Function
#Region "BRANCH"

    Public Function InitBranchSqlCode(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitBranchSqlCode = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ", BranchID, CompanyID) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ', '', '')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitBranchSqlCode = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z00Common.InitSqlCode> " & ex.Message)
        End Try
    End Function

#End Region

End Class
