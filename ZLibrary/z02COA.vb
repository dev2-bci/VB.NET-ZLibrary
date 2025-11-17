Imports ZLibrary
Imports ZSelection
Public Class z02COA
    Function Coa_RptLevel_Array() As Object
        Try
            Dim x(4) As String
            x(0) = "A"
            x(1) = "H"
            x(2) = "H1"
            x(3) = "H2"
            Coa_RptLevel_Array = x
        Catch ex As Exception
            MsgBox("<f02COA.Coa_RptLevel_Array> " & ex.Message)
            Coa_RptLevel_Array = Nothing
        End Try
    End Function

    Function Coa_RptLevel_Exist(ByVal vCoaRptLevel) As Boolean
        Try
            Dim retval As Object
            Dim obj
            retval = Coa_RptLevel_Array()
            For Each obj In retval
                If vCoaRptLevel = obj Then
                    Coa_RptLevel_Exist = True
                    Exit Function
                End If
            Next
            Coa_RptLevel_Exist = False
        Catch ex As Exception
            MsgBox("<f02COA.Coa_RptLevel_Exist> " & ex.Message)
            Coa_RptLevel_Exist = False
        End Try
    End Function
    'finish
    Public Function InitSqlCode(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode = 0

        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",ledgercode,subledgercode , InternalBranch 
                                       ) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ','','' , '')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z02COA.InitSqlCode> " & ex.Message)
        End Try
    End Function
    'finish wenkai rewrited
    Sub Coa_Process(ByVal vPeriod As String)
        Try
            Dim vDs02Coa As New DataSet
            Dim vCurrentYear As Double
            Dim x As Integer, LSsql As String

            vDs02Coa = cls00Connection.getDataSet("SELECT * FROM m02ChartOfAccounts", vpConnStr)

            'Display the information
            Dim f00Prompt As New f00Prompt
            f00Prompt.Enabled = False
            f00Prompt.BtnYes.Visible = False
            f00Prompt.btnNo.Visible = False
            f00Prompt.Show()
            Windows.Forms.Application.DoEvents()
            f00Prompt.Text = "Processing"
            With vDs02Coa.Tables(0)
                For i = 0 To .Rows.Count - 1
                    vCurrentYear = 0
                    Dim DblCurrentPeriod As Double = 0 : Dim DblPrevToDate As Double = 0
                    f00Prompt.lblDesc.Text = "Ledger Code" & vbCrLf & vbCrLf & cls00Regional.Nothing_toString(.Rows(i)!ledgerCode)

                    Select Case Val(Right(vPeriod, 2))
                        Case 1
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod01))
                        Case 2
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod02))
                        Case 3
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod03))
                        Case 4
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod04))
                        Case 5
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod05))
                        Case 6
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod06))
                        Case 7
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod07))
                        Case 8
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod08))
                        Case 9
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod09))
                        Case 10
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod10))
                        Case 11
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod11))
                        Case 12
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod12))
                        Case 13
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod13))
                        Case 14
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod14))
                        Case 15
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod15))
                        Case 16
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod16))
                        Case 17
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod17))
                        Case 18
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod18))
                        Case 19
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod19))
                        Case 20
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod20))
                        Case 21
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod21))
                        Case 22
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod22))
                        Case 23
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod23))
                        Case 24
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod24))
                    End Select


                    Dim dblPreviousPeriod As Double = Val(cls00Regional.Nothing_toString(.Rows(i)!PreviousPeriod))

                    Select Case Val(Right(vPeriod - 1, 2))
                        Case 0
                            dblPreviousPeriod = 0
                        Case 1
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod01))
                        Case 2
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod02))
                        Case 3
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod03))
                        Case 4
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod04))
                        Case 5
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod05))
                        Case 6
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod06))
                        Case 7
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod07))
                        Case 8
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod08))
                        Case 9
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod09))
                        Case 10
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod10))
                        Case 11
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod11))
                        Case 12
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod12))
                        Case 13
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod13))
                        Case 14
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod14))
                        Case 15
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod15))
                        Case 16
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod16))
                        Case 17
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod17))
                        Case 18
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod18))
                        Case 19
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod19))
                        Case 20
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod20))
                        Case 21
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod21))
                        Case 22
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod22))
                        Case 23
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod23))
                    End Select

                    If Val(Right(vPeriod, 2)) >= 1 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod01)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 2 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod02)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 3 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod03)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 4 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod04)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 5 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod05)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 6 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod06)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 7 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod07)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 8 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod08)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 9 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod09)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 10 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod10)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 11 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod11)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 12 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod12)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 13 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod13)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 14 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod14)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 15 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod15)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 16 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod16)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 17 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod17)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 18 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod18)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 19 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod19)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 20 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod20)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 21 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod21)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 22 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod22)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 23 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod23)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 24 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod24)) + vpMini, 2)
                    End If

                    Dim DblCurrentYear As Double = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentYear))

                    DblCurrentYear = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentOpening)) + vCurrentYear
                    '[ANDREW] 020908 1138 ST200809-000006 To get the Previous To Date amount for the Ledger _
                    '**Amt up to Previous period is the Amt up to Current period less the amt of current period
                    DblPrevToDate = Val(cls00Regional.Nothing_toString(.Rows(i)!PrevToDate))
                    DblPrevToDate = DblCurrentYear - DblCurrentPeriod

                    If cls00Connection.UpdateData("update m02ChartOfAccounts set CurrentPeriod=" & DblCurrentPeriod & ",PreviousPeriod=" & dblPreviousPeriod & ",PrevToDate=" & DblPrevToDate & ",CurrentYear=" & DblCurrentYear & " where code=" & cls00Regional.Nothing_toString(.Rows(i)!code) & " ", vpConnStr) = False Then MsgBox("update error!")
                    Windows.Forms.Application.DoEvents()
                Next i

                vDs02Coa.Clear()
                vDs02Coa.Dispose()

                If cls00Connection.UpdateData("DELETE m02GlTransaction WHERE TransSubReference = 'EXVALUATION'", vpConnStr) = False Then MsgBox("delete TransSubReference error!")

                If cls00Connection.UpdateData("UPDATE m02ChartOfAccounts SET CurrentPeriod" & Right(vPeriod, 2) & " = 0 WHERE CurrentPeriod" & Right(vPeriod, 2) & " IS NULL", vpConnStr) = False Then MsgBox("update  error!")

                If cls00Connection.UpdateData("UPDATE m02ChartOfAccounts SET CurrentPeriod = (SELECT SUM(CurrentPeriod" & Right(vPeriod, 2) & ") FROM m02ChartOfAccounts,m02Gl WHERE m02ChartOfAccounts.GlId = m02Gl.GlId AND LEFT (m02Gl.Sequence,2) = 'PL') WHERE LedgerCode = '" & vppLedgerRetainEarning & "'", vpConnStr) = False Then MsgBox("delete TransSubReference error!")

                If Right(vPeriod, 2) <> "01" Then '[ANDREW] 290808 1535 ST200808-000107
                    If cls00Connection.UpdateData("UPDATE m02ChartOfAccounts SET PreviousPeriod = 0 WHERE PreviousPeriod IS NULL ", vpConnStr) = False Then MsgBox("update error!")
                    If cls00Connection.UpdateData("UPDATE m02ChartOfAccounts SET PreviousPeriod = (SELECT SUM(CurrentPeriod" & Right(vPeriod - 1, 2) & ") FROM m02ChartOfAccounts, m02Gl WHERE m02ChartOfAccounts.GlId = m02Gl.GlId AND LEFT (m02Gl.Sequence,2) = 'PL') WHERE LedgerCode = '" & vppLedgerRetainEarning & "' ", vpConnStr) = False Then MsgBox("update error!")
                End If

                For x = 1 To Val(Right(vPeriod, 2))
                    If cls00Connection.UpdateData("UPDATE m02ChartOfAccounts SET CurrentPeriod" & Format(Val(Str(x)), "00") & " = 0 WHERE CurrentPeriod" & Format(Val(Str(x)), "00") & " IS NULL", vpConnStr) = False Then MsgBox("update  error!")
                    If cls00Connection.UpdateData("UPDATE m02ChartOfAccounts SET CurrentYear = CurrentYear + (SELECT SUM(CurrentPeriod" & Format(Val(Str(x)), "00") & ") FROM m02ChartOfAccounts,m02Gl WHERE m02ChartOfAccounts.GlId = m02Gl.GlId AND LEFT (m02Gl.Sequence,2) = 'PL') WHERE LedgerCode = '" & vppLedgerRetainEarning & "'", vpConnStr) = False Then MsgBox("update  error!")
                Next x

                '[/ANDREW] 050508 1525 ST200805-000011 'Calculate Retain Earning with SubLedgerCode(Branch)
                If vppLedgerRetainDept = "Y" Then
                    Dim LDs02RetainDept As New DataSet
                    LSsql = "SELECT * FROM m02ChartOfAccounts WHERE LedgerCode = '" & vppLedgerRetainEarning & "' " _
                          & "AND SubLedgerCode <> '' "
                    LDs02RetainDept = cls00Connection.getDataSet(LSsql, vpConnStr)

                    With LDs02RetainDept.Tables(0)
                        If .Rows.Count > 0 Then
                            For II = 0 To .Rows.Count - 1
                                'Get Retain Earning - CurrentPeriod with SubLedgerCode
                                LSsql = "UPDATE m02ChartOfAccounts SET CurrentPeriod = " _
                                      & "(SELECT SUM(CurrentPeriod" & Right(vPeriod, 2) & ") " _
                                      & "FROM m02ChartOfAccounts A, m02Gl B WHERE A.GlId = B.GlId " _
                                      & "AND LEFT(B.Sequence, 2) = 'PL' " _
                                      & "AND A.SubLedgerCode = '" & cls00Regional.Nothing_toString(.Rows(II)!subLedgerCode) & "" & "') " _
                                      & "WHERE LedgerCode = '" & vppLedgerRetainEarning & "' " _
                                      & "AND SubLedgerCode = '" & cls00Regional.Nothing_toString(.Rows(II)!subLedgerCode) & "" & "' "
                                If cls00Connection.UpdateData(LSsql, vpConnStr) = False Then MsgBox("UPDATE ERROR")

                                'Reset CurrentYear amount for all SubLedger
                                LSsql = "UPDATE m02ChartOfAccounts SET CurrentYear = 0 " _
                                      & "WHERE LedgerCode = '" & vppLedgerRetainEarning & "' " _
                                      & "AND SubLedgerCode = '" & cls00Regional.Nothing_toString(.Rows(II)!subLedgerCode) & "' "
                                If cls00Connection.UpdateData(LSsql, vpConnStr) = False Then MsgBox("UPDATE ERROR")

                                'Get Retain Earning - CurrentYear with SubLedgerCode
                                For x = 1 To Val(Right(vPeriod, 2))
                                    LSsql = "UPDATE m02ChartOfAccounts SET CurrentYear = CurrentYear + " _
                                          & "(SELECT SUM(CurrentPeriod" & Format(x, "00") & ") " _
                                          & "FROM m02ChartOfAccounts A, m02Gl B " _
                                          & "WHERE A.GlId = B.GlId AND LEFT(B.Sequence, 2) = 'PL' " _
                                          & "AND A.SubLedgerCode = '" & cls00Regional.Nothing_toString(.Rows(II)!subLedgerCode) & "') " _
                                          & "WHERE LedgerCode = '" & vppLedgerRetainEarning & "' " _
                                          & "AND SubLedgerCode = '" & cls00Regional.Nothing_toString(.Rows(II)!subLedgerCode) & "" & "' "
                                    If cls00Connection.UpdateData(LSsql, vpConnStr) = False Then MsgBox("UPDATE ERROR")
                                Next x
                            Next II
                        End If
                    End With
                End If '[ANDREW/]
                If cls00Connection.UpdateData("UPDATE m07Parameter SET Value = '" & vPeriod & "' WHERE Name = 'PERIOD-LAST-PROCESS'", vpConnStr) = False Then MsgBox("UPDATE ERROR")
                vppPeriodLastProcess = vPeriod
                f00Prompt.Close()
                f00Prompt.Dispose()

                Windows.Forms.Application.DoEvents()
            End With
        Catch ex As Exception
            MsgBox("<z02COA.Coa_Process> " & ex.Message)
        End Try
    End Sub

    Sub Coa_Process_Comparission(ByVal vPeriod As String)
        Try
            Dim vDs02Coa As New DataSet
            Dim vCurrentYear As Double
            Dim x As Integer, LSsql As String

            vDs02Coa = cls00Connection.getDataSet("SELECT * FROM m02COAComparision  ", vpConnStr)

            'Display the information
            Dim f00Prompt As New f00Prompt
            f00Prompt.Enabled = False
            f00Prompt.btnYes.Visible = False
            f00Prompt.btnNo.Visible = False
            f00Prompt.Show()
            Windows.Forms.Application.DoEvents()
            f00Prompt.Text = "Processing"
            With vDs02Coa.Tables(0)
                For i = 0 To .Rows.Count - 1
                    vCurrentYear = 0
                    Dim DblCurrentPeriod As Double = 0 : Dim DblPrevToDate As Double = 0
                    f00Prompt.lblDesc.Text = "Ledger Code" & vbCrLf & vbCrLf & cls00Regional.Nothing_toString(.Rows(i)!ledgerCode)

                    Select Case Val(Right(vPeriod, 2))
                        Case 1
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod01))
                        Case 2
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod02))
                        Case 3
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod03))
                        Case 4
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod04))
                        Case 5
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod05))
                        Case 6
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod06))
                        Case 7
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod07))
                        Case 8
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod08))
                        Case 9
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod09))
                        Case 10
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod10))
                        Case 11
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod11))
                        Case 12
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod12))
                        Case 13
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod13))
                        Case 14
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod14))
                        Case 15
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod15))
                        Case 16
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod16))
                        Case 17
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod17))
                        Case 18
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod18))
                        Case 19
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod19))
                        Case 20
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod20))
                        Case 21
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod21))
                        Case 22
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod22))
                        Case 23
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod23))
                        Case 24
                            DblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod24))
                    End Select


                    Dim dblPreviousPeriod As Double = Val(cls00Regional.Nothing_toString(.Rows(i)!PreviousPeriod))

                    Select Case Val(Right(vPeriod - 1, 2))
                        Case 0
                            dblPreviousPeriod = 0
                        Case 1
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod01))
                        Case 2
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod02))
                        Case 3
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod03))
                        Case 4
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod04))
                        Case 5
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod05))
                        Case 6
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod06))
                        Case 7
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod07))
                        Case 8
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod08))
                        Case 9
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod09))
                        Case 10
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod10))
                        Case 11
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod11))
                        Case 12
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod12))
                        Case 13
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod13))
                        Case 14
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod14))
                        Case 15
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod15))
                        Case 16
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod16))
                        Case 17
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod17))
                        Case 18
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod18))
                        Case 19
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod19))
                        Case 20
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod20))
                        Case 21
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod21))
                        Case 22
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod22))
                        Case 23
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod23))
                    End Select

                    If Val(Right(vPeriod, 2)) >= 1 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod01)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 2 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod02)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 3 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod03)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 4 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod04)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 5 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod05)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 6 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod06)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 7 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod07)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 8 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod08)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 9 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod09)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 10 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod10)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 11 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod11)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 12 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod12)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 13 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod13)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 14 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod14)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 15 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod15)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 16 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod16)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 17 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod17)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 18 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod18)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 19 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod19)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 20 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod20)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 21 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod21)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 22 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod22)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 23 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod23)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 24 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod24)) + vpMini, 2)
                    End If

                    Dim DblCurrentYear As Double = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentYear))

                    DblCurrentYear = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentOpening)) + vCurrentYear

                    If cls00Connection.UpdateData("update m02COAComparision set CurrentPeriod=" & DblCurrentPeriod & ",PreviousPeriod=" & dblPreviousPeriod & ",CurrentYear=" & DblCurrentYear & " where code=" & cls00Regional.Nothing_toString(.Rows(i)!code) & " ", vpConnStr) = False Then MsgBox("update error!")
                    Windows.Forms.Application.DoEvents()
                Next i

                vDs02Coa.Clear()
                vDs02Coa.Dispose()

                If cls00Connection.UpdateData("DELETE m02GlTransaction WHERE TransSubReference = 'EXVALUATION'", vpConnStr) = False Then MsgBox("delete TransSubReference error!")

                If cls00Connection.UpdateData("UPDATE m02COAComparision SET CurrentPeriod" & Right(vPeriod, 2) & " = 0 WHERE CurrentPeriod" & Right(vPeriod, 2) & " IS NULL", vpConnStr) = False Then MsgBox("update  error!")

                If cls00Connection.UpdateData("UPDATE m02COAComparision SET CurrentPeriod = (SELECT SUM(CurrentPeriod" & Right(vPeriod, 2) & ") FROM m02COAComparision,m02Gl WHERE m02COAComparision.GlId = m02Gl.GlId AND LEFT (m02Gl.Sequence,2) = 'PL') WHERE LedgerCode = '" & vppLedgerRetainEarning & "'", vpConnStr) = False Then MsgBox("delete TransSubReference error!")

                If Right(vPeriod, 2) <> "01" Then
                    If cls00Connection.UpdateData("UPDATE m02COAComparision SET PreviousPeriod = 0 WHERE PreviousPeriod IS NULL ", vpConnStr) = False Then MsgBox("update error!")
                    If cls00Connection.UpdateData("UPDATE m02COAComparision SET PreviousPeriod = (SELECT SUM(CurrentPeriod" & Right(vPeriod - 1, 2) & ") FROM m02COAComparision, m02Gl WHERE m02COAComparision.GlId = m02Gl.GlId AND LEFT (m02Gl.Sequence,2) = 'PL') WHERE LedgerCode = '" & vppLedgerRetainEarning & "' ", vpConnStr) = False Then MsgBox("update error!")
                End If

                For x = 1 To Val(Right(vPeriod, 2))
                    If cls00Connection.UpdateData("UPDATE m02COAComparision SET CurrentPeriod" & Format(Val(Str(x)), "00") & " = 0 WHERE CurrentPeriod" & Format(Val(Str(x)), "00") & " IS NULL", vpConnStr) = False Then MsgBox("update  error!")
                    If cls00Connection.UpdateData("UPDATE m02COAComparision SET CurrentYear = CurrentYear + (SELECT SUM(CurrentPeriod" & Format(Val(Str(x)), "00") & ") FROM m02COAComparision,m02Gl WHERE m02COAComparision.GlId = m02Gl.GlId AND LEFT (m02Gl.Sequence,2) = 'PL') WHERE LedgerCode = '" & vppLedgerRetainEarning & "'", vpConnStr) = False Then MsgBox("update  error!")
                Next x

                If vppLedgerRetainDept = "Y" Then
                    Dim LDs02RetainDept As New DataSet
                    LSsql = "SELECT * FROM m02COAComparision WHERE LedgerCode = '" & vppLedgerRetainEarning & "' " _
                          & "AND SubLedgerCode <> '' "
                    LDs02RetainDept = cls00Connection.getDataSet(LSsql, vpConnStr)

                    With LDs02RetainDept.Tables(0)
                        If .Rows.Count > 0 Then
                            For II = 0 To .Rows.Count - 1

                                LSsql = "UPDATE m02COAComparision SET CurrentPeriod = " _
                                      & "(SELECT SUM(CurrentPeriod" & Right(vPeriod, 2) & ") " _
                                      & "FROM m02COAComparision A, m02Gl B WHERE A.GlId = B.GlId " _
                                      & "AND LEFT(B.Sequence, 2) = 'PL' " _
                                      & "AND A.SubLedgerCode = '" & cls00Regional.Nothing_toString(.Rows(II)!subLedgerCode) & "" & "') " _
                                      & "WHERE LedgerCode = '" & vppLedgerRetainEarning & "' " _
                                      & "AND SubLedgerCode = '" & cls00Regional.Nothing_toString(.Rows(II)!subLedgerCode) & "" & "' "
                                If cls00Connection.UpdateData(LSsql, vpConnStr) = False Then MsgBox("UPDATE ERROR")


                                LSsql = "UPDATE m02COAComparision SET CurrentYear = 0 " _
                                      & "WHERE LedgerCode = '" & vppLedgerRetainEarning & "' " _
                                      & "AND SubLedgerCode = '" & cls00Regional.Nothing_toString(.Rows(II)!subLedgerCode) & "' "
                                If cls00Connection.UpdateData(LSsql, vpConnStr) = False Then MsgBox("UPDATE ERROR")

                                For x = 1 To Val(Right(vPeriod, 2))
                                    LSsql = "UPDATE m02COAComparision SET CurrentYear = CurrentYear + " _
                                          & "(SELECT SUM(CurrentPeriod" & Format(x, "00") & ") " _
                                          & "FROM m02COAComparision A, m02Gl B " _
                                          & "WHERE A.GlId = B.GlId AND LEFT(B.Sequence, 2) = 'PL' " _
                                          & "AND A.SubLedgerCode = '" & cls00Regional.Nothing_toString(.Rows(II)!subLedgerCode) & "') " _
                                          & "WHERE LedgerCode = '" & vppLedgerRetainEarning & "' " _
                                          & "AND SubLedgerCode = '" & cls00Regional.Nothing_toString(.Rows(II)!subLedgerCode) & "" & "' "
                                    If cls00Connection.UpdateData(LSsql, vpConnStr) = False Then MsgBox("UPDATE ERROR")
                                Next x
                            Next II
                        End If
                    End With
                End If
                If cls00Connection.UpdateData("UPDATE m07Parameter SET Value = '" & vPeriod & "' WHERE Name = 'PERIOD-LAST-PROCESS'", vpConnStr) = False Then MsgBox("UPDATE ERROR")
                vppPeriodLastProcess = vPeriod
                f00Prompt.Close()
                f00Prompt.Dispose()

                Windows.Forms.Application.DoEvents()
            End With
        Catch ex As Exception
            MsgBox("<z02COA.Coa_Process_Comparission> " & ex.Message)
        End Try
    End Sub

    Sub Coa_Process_Comparission_Ex(ByVal vPeriod As String)
        Try
            Dim vDs02Coa As New DataSet
            Dim vCurrentYear As Double
            Dim x As Integer

            vDs02Coa = cls00Connection.getDataSet("SELECT * FROM m02COAComparision ", vpConnStr)

            'Display the information
            Dim f00Prompt As New f00Prompt
            f00Prompt.Enabled = False
            f00Prompt.btnYes.Visible = False
            f00Prompt.btnNo.Visible = False
            f00Prompt.Show()
            Windows.Forms.Application.DoEvents()
            f00Prompt.Text = "Processing"
            With vDs02Coa.Tables(0)
                For i = 0 To .Rows.Count - 1
                    vCurrentYear = 0
                    Dim DblExPeriod As Double = 0 : Dim DblPrevToDate As Double = 0
                    f00Prompt.lblDesc.Text = "Ledger Code" & vbCrLf & vbCrLf & cls00Regional.Nothing_toString(.Rows(i)!ledgerCode)

                    Select Case Val(Right(vPeriod, 2))
                        Case 1
                            DblExPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod01))
                        Case 2
                            DblExPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod02))
                        Case 3
                            DblExPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod03))
                        Case 4
                            DblExPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod04))
                        Case 5
                            DblExPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod05))
                        Case 6
                            DblExPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod06))
                        Case 7
                            DblExPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod07))
                        Case 8
                            DblExPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod08))
                        Case 9
                            DblExPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod09))
                        Case 10
                            DblExPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod10))
                        Case 11
                            DblExPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod11))
                        Case 12
                            DblExPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod12))
                        Case 13
                            DblExPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod13))
                        Case 14
                            DblExPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod14))
                        Case 15
                            DblExPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod15))
                        Case 16
                            DblExPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod16))
                        Case 17
                            DblExPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod17))
                        Case 18
                            DblExPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod18))
                        Case 19
                            DblExPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod19))
                        Case 20
                            DblExPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod20))
                        Case 21
                            DblExPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod21))
                        Case 22
                            DblExPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod22))
                        Case 23
                            DblExPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod23))
                        Case 24
                            DblExPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod24))
                    End Select


                    Dim dblPreviousPeriod As Double = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPreviousPeriod))

                    Select Case Val(Right(vPeriod - 1, 2))
                        Case 0
                            dblPreviousPeriod = 0
                        Case 1
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod01))
                        Case 2
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod02))
                        Case 3
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod03))
                        Case 4
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod04))
                        Case 5
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod05))
                        Case 6
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod06))
                        Case 7
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod07))
                        Case 8
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod08))
                        Case 9
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod09))
                        Case 10
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod10))
                        Case 11
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod11))
                        Case 12
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod12))
                        Case 13
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod13))
                        Case 14
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod14))
                        Case 15
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod15))
                        Case 16
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod16))
                        Case 17
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod17))
                        Case 18
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod18))
                        Case 19
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod19))
                        Case 20
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod20))
                        Case 21
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod21))
                        Case 22
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod22))
                        Case 23
                            dblPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod23))
                    End Select

                    If Val(Right(vPeriod, 2)) >= 1 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod01)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 2 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod02)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 3 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod03)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 4 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod04)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 5 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod05)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 6 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod06)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 7 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod07)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 8 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod08)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 9 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod09)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 10 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod10)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 11 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod11)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 12 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod12)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 13 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod13)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 14 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod14)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 15 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod15)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 16 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod16)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 17 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod17)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 18 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod18)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 19 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod19)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 20 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod20)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 21 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod21)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 22 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod22)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 23 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod23)) + vpMini, 2)
                    End If

                    If Val(Right(vPeriod, 2)) >= 24 Then
                        vCurrentYear = Math.Round(vCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!ExPeriod24)) + vpMini, 2)
                    End If

                    Dim DblCurrentYear As Double = Val(cls00Regional.Nothing_toString(.Rows(i)!ExYear))

                    DblCurrentYear = Val(cls00Regional.Nothing_toString(.Rows(i)!ExOpening)) + vCurrentYear

                    If cls00Connection.UpdateData("update m02COAComparision set ExPeriod=" & DblExPeriod & ",ExPreviousPeriod=" & dblPreviousPeriod & ",ExYear=" & DblCurrentYear & " where code=" & cls00Regional.Nothing_toString(.Rows(i)!code) & " ", vpConnStr) = False Then MsgBox("update error!")
                    Windows.Forms.Application.DoEvents()
                Next i

                vDs02Coa.Clear()
                vDs02Coa.Dispose()

                If cls00Connection.UpdateData("DELETE m02GlTransaction WHERE TransSubReference = 'EXVALUATION'", vpConnStr) = False Then MsgBox("delete TransSubReference error!")

                If cls00Connection.UpdateData("UPDATE m02COAComparision SET ExPeriod" & Right(vPeriod, 2) & " = 0 WHERE ExPeriod" & Right(vPeriod, 2) & " IS NULL", vpConnStr) = False Then MsgBox("update  error!")

                If cls00Connection.UpdateData("UPDATE m02COAComparision SET ExPeriod = (SELECT SUM(ExPeriod" & Right(vPeriod, 2) & ") FROM m02COAComparision,m02Gl WHERE m02COAComparision.GlId = m02Gl.GlId AND LEFT (m02Gl.Sequence,2) = 'PL') WHERE LedgerCode = '" & vppLedgerRetainEarning & "'", vpConnStr) = False Then MsgBox("delete TransSubReference error!")

                If Right(vPeriod, 2) <> "01" Then
                    If cls00Connection.UpdateData("UPDATE m02COAComparision SET ExPreviousPeriod = 0 WHERE ExPreviousPeriod IS NULL ", vpConnStr) = False Then MsgBox("update error!")
                    If cls00Connection.UpdateData("UPDATE m02COAComparision SET ExPreviousPeriod = (SELECT SUM(ExPeriod" & Right(vPeriod - 1, 2) & ") FROM m02COAComparision, m02Gl WHERE m02COAComparision.GlId = m02Gl.GlId AND LEFT (m02Gl.Sequence,2) = 'PL') WHERE LedgerCode = '" & vppLedgerRetainEarning & "' ", vpConnStr) = False Then MsgBox("update error!")
                End If

                For x = 1 To Val(Right(vPeriod, 2))
                    If cls00Connection.UpdateData("UPDATE m02COAComparision SET ExPeriod" & Format(Val(Str(x)), "00") & " = 0 WHERE ExPeriod" & Format(Val(Str(x)), "00") & " IS NULL", vpConnStr) = False Then MsgBox("update  error!")
                    If cls00Connection.UpdateData("UPDATE m02COAComparision SET ExYear = ExYear + (SELECT SUM(ExPeriod" & Format(Val(Str(x)), "00") & ") FROM m02COAComparision,m02Gl WHERE m02COAComparision.GlId = m02Gl.GlId AND LEFT (m02Gl.Sequence,2) = 'PL') WHERE LedgerCode = '" & vppLedgerRetainEarning & "'", vpConnStr) = False Then MsgBox("update  error!")
                Next x



                vppPeriodLastProcess = vPeriod
                f00Prompt.Close()
                f00Prompt.Dispose()

                Windows.Forms.Application.DoEvents()
            End With
        Catch ex As Exception
            MsgBox("<z02COA.Coa_Process_Comparission_Ex> " & ex.Message)
        End Try
    End Sub

    Public Sub Coa_ProcessGP(ByVal pPeriod As String)
        Dim ds02COASls As DataSet = cls00Connection.getDataSet("SELECT SUM(CurrentYear) AS CurrentYear, SUM(CurrentPeriod) AS CurrentPeriod, " & _
                                                            " SUM(CurrentOpening) AS CurrentOpening, SUM(CurrentPeriod01) AS CurrentPeriod01," & _
                                                            " SUM(CurrentPeriod02) AS CurrentPeriod02, SUM(CurrentPeriod03) AS CurrentPeriod03," & _
                                                            " SUM(CurrentPeriod04) AS CurrentPeriod04, SUM(CurrentPeriod05) AS CurrentPeriod05," & _
                                                            " SUM(CurrentPeriod06) AS CurrentPeriod06, SUM(CurrentPeriod07) AS CurrentPeriod07," & _
                                                            " SUM(CurrentPeriod08) AS CurrentPeriod08, SUM(CurrentPeriod09) AS CurrentPeriod09," & _
                                                            " SUM(CurrentPeriod10) AS CurrentPeriod10, SUM(CurrentPeriod11) AS CurrentPeriod11," & _
                                                            " SUM(CurrentPeriod12) AS CurrentPeriod12, SUM(ExPeriod01) AS ExPeriod01," & _
                                                            " SUM(ExPeriod02) AS ExPeriod02, SUM(ExPeriod03) AS ExPeriod03," & _
                                                            " SUM(ExPeriod04) AS ExPeriod04, SUM(ExPeriod05) AS ExPeriod05," & _
                                                            " SUM(ExPeriod06) AS ExPeriod06, SUM(ExPeriod07) AS ExPeriod07," & _
                                                            " SUM(ExPeriod08) AS ExPeriod08, SUM(ExPeriod09) AS ExPeriod09," & _
                                                            " SUM(ExPeriod10) AS ExPeriod10, SUM(ExPeriod11) AS ExPeriod11," & _
                                                            " SUM(ExPeriod12) AS ExPeriod12, SUM(CurrentPeriod13) AS CurrentPeriod13," & _
                                                            " SUM(ExPeriod00) AS ExPeriod00, SUM(ExPeriod13) AS ExPeriod13," & _
                                                            " SUM(OrgCurrentOpening) AS OrgCurrentOpening, SUM(OrgCurrentPeriod01) AS OrgCurrentPeriod01," & _
                                                            " SUM(OrgCurrentPeriod02) AS OrgCurrentPeriod02, SUM(OrgCurrentPeriod03) AS OrgCurrentPeriod03," & _
                                                            " SUM(OrgCurrentPeriod04) AS OrgCurrentPeriod04, SUM(OrgCurrentPeriod05) AS OrgCurrentPeriod05," & _
                                                            " SUM(OrgCurrentPeriod06) AS OrgCurrentPeriod06, SUM(OrgCurrentPeriod07) AS OrgCurrentPeriod07," & _
                                                            " SUM(OrgCurrentPeriod08) AS OrgCurrentPeriod08, SUM(OrgCurrentPeriod09) AS OrgCurrentPeriod09," & _
                                                            " SUM(OrgCurrentPeriod10) AS OrgCurrentPeriod10, SUM(OrgCurrentPeriod11) AS OrgCurrentPeriod11," & _
                                                            " SUM(OrgCurrentPeriod12) AS OrgCurrentPeriod12, SUM(OrgCurrentPeriod13) AS OrgCurrentPeriod13," & _
                                                            " SUM(CurrentPeriod14) AS CurrentPeriod14, SUM(CurrentPeriod15) AS CurrentPeriod15," & _
                                                            " SUM(CurrentPeriod16) AS CurrentPeriod16, SUM(CurrentPeriod17) AS CurrentPeriod17," & _
                                                            " SUM(CurrentPeriod18) AS CurrentPeriod18, SUM(CurrentPeriod19) AS CurrentPeriod19," & _
                                                            " SUM(CurrentPeriod20) AS CurrentPeriod20, SUM(CurrentPeriod21) AS CurrentPeriod21," & _
                                                            " SUM(CurrentPeriod22) AS CurrentPeriod22, SUM(CurrentPeriod23) AS CurrentPeriod23," & _
                                                            " SUM(CurrentPeriod24) AS CurrentPeriod24, SUM(OrgCurrentPeriod14) AS OrgCurrentPeriod14," & _
                                                            " SUM(OrgCurrentPeriod15) AS OrgCurrentPeriod15, SUM(OrgCurrentPeriod16) AS OrgCurrentPeriod16," & _
                                                            " SUM(OrgCurrentPeriod17) AS OrgCurrentPeriod17, SUM(OrgCurrentPeriod18) AS OrgCurrentPeriod18," & _
                                                            " SUM(OrgCurrentPeriod19) AS OrgCurrentPeriod19, SUM(OrgCurrentPeriod20) AS OrgCurrentPeriod20," & _
                                                            " SUM(OrgCurrentPeriod21) AS OrgCurrentPeriod21, SUM(OrgCurrentPeriod22) AS OrgCurrentPeriod22," & _
                                                            " SUM(OrgCurrentPeriod23) AS OrgCurrentPeriod23, SUM(OrgCurrentPeriod24) AS OrgCurrentPeriod24," & _
                                                            " SUM(ExPeriod14) AS ExPeriod14, SUM(ExPeriod15) AS ExPeriod15," & _
                                                            " SUM(ExPeriod16) AS ExPeriod16, SUM(ExPeriod17) AS ExPeriod17," & _
                                                            " SUM(ExPeriod18) AS ExPeriod18, SUM(ExPeriod19) AS ExPeriod19," & _
                                                            " SUM(ExPeriod20) AS ExPeriod20, SUM(ExPeriod21) AS ExPeriod21," & _
                                                            " SUM(ExPeriod22) AS ExPeriod22, SUM(ExPeriod23) AS ExPeriod23," & _
                                                            " SUM(ExPeriod24) AS ExPeriod24, SUM(RangePeriod) AS RangePeriod," & _
                                                            " SUM(PreviousPeriod) AS PreviousPeriod, SUM(PrevToDate) AS PrevToDate" & _
                                                            " FROM m02ChartOfAccounts A Inner Join m02GL B On A.GlID=B.GlID WHERE B.GlClass='SALES' ")


        Dim ds02COACos As DataSet = cls00Connection.getDataSet("SELECT SUM(CurrentYear) AS CurrentYear, SUM(CurrentPeriod) AS CurrentPeriod, " & _
                                                            " SUM(CurrentOpening) AS CurrentOpening, SUM(CurrentPeriod01) AS CurrentPeriod01," & _
                                                            " SUM(CurrentPeriod02) AS CurrentPeriod02, SUM(CurrentPeriod03) AS CurrentPeriod03," & _
                                                            " SUM(CurrentPeriod04) AS CurrentPeriod04, SUM(CurrentPeriod05) AS CurrentPeriod05," & _
                                                            " SUM(CurrentPeriod06) AS CurrentPeriod06, SUM(CurrentPeriod07) AS CurrentPeriod07," & _
                                                            " SUM(CurrentPeriod08) AS CurrentPeriod08, SUM(CurrentPeriod09) AS CurrentPeriod09," & _
                                                            " SUM(CurrentPeriod10) AS CurrentPeriod10, SUM(CurrentPeriod11) AS CurrentPeriod11," & _
                                                            " SUM(CurrentPeriod12) AS CurrentPeriod12, SUM(ExPeriod01) AS ExPeriod01," & _
                                                            " SUM(ExPeriod02) AS ExPeriod02, SUM(ExPeriod03) AS ExPeriod03," & _
                                                            " SUM(ExPeriod04) AS ExPeriod04, SUM(ExPeriod05) AS ExPeriod05," & _
                                                            " SUM(ExPeriod06) AS ExPeriod06, SUM(ExPeriod07) AS ExPeriod07," & _
                                                            " SUM(ExPeriod08) AS ExPeriod08, SUM(ExPeriod09) AS ExPeriod09," & _
                                                            " SUM(ExPeriod10) AS ExPeriod10, SUM(ExPeriod11) AS ExPeriod11," & _
                                                            " SUM(ExPeriod12) AS ExPeriod12, SUM(CurrentPeriod13) AS CurrentPeriod13," & _
                                                            " SUM(ExPeriod00) AS ExPeriod00, SUM(ExPeriod13) AS ExPeriod13," & _
                                                            " SUM(OrgCurrentOpening) AS OrgCurrentOpening, SUM(OrgCurrentPeriod01) AS OrgCurrentPeriod01," & _
                                                            " SUM(OrgCurrentPeriod02) AS OrgCurrentPeriod02, SUM(OrgCurrentPeriod03) AS OrgCurrentPeriod03," & _
                                                            " SUM(OrgCurrentPeriod04) AS OrgCurrentPeriod04, SUM(OrgCurrentPeriod05) AS OrgCurrentPeriod05," & _
                                                            " SUM(OrgCurrentPeriod06) AS OrgCurrentPeriod06, SUM(OrgCurrentPeriod07) AS OrgCurrentPeriod07," & _
                                                            " SUM(OrgCurrentPeriod08) AS OrgCurrentPeriod08, SUM(OrgCurrentPeriod09) AS OrgCurrentPeriod09," & _
                                                            " SUM(OrgCurrentPeriod10) AS OrgCurrentPeriod10, SUM(OrgCurrentPeriod11) AS OrgCurrentPeriod11," & _
                                                            " SUM(OrgCurrentPeriod12) AS OrgCurrentPeriod12, SUM(OrgCurrentPeriod13) AS OrgCurrentPeriod13," & _
                                                            " SUM(CurrentPeriod14) AS CurrentPeriod14, SUM(CurrentPeriod15) AS CurrentPeriod15," & _
                                                            " SUM(CurrentPeriod16) AS CurrentPeriod16, SUM(CurrentPeriod17) AS CurrentPeriod17," & _
                                                            " SUM(CurrentPeriod18) AS CurrentPeriod18, SUM(CurrentPeriod19) AS CurrentPeriod19," & _
                                                            " SUM(CurrentPeriod20) AS CurrentPeriod20, SUM(CurrentPeriod21) AS CurrentPeriod21," & _
                                                            " SUM(CurrentPeriod22) AS CurrentPeriod22, SUM(CurrentPeriod23) AS CurrentPeriod23," & _
                                                            " SUM(CurrentPeriod24) AS CurrentPeriod24, SUM(OrgCurrentPeriod14) AS OrgCurrentPeriod14," & _
                                                            " SUM(OrgCurrentPeriod15) AS OrgCurrentPeriod15, SUM(OrgCurrentPeriod16) AS OrgCurrentPeriod16," & _
                                                            " SUM(OrgCurrentPeriod17) AS OrgCurrentPeriod17, SUM(OrgCurrentPeriod18) AS OrgCurrentPeriod18," & _
                                                            " SUM(OrgCurrentPeriod19) AS OrgCurrentPeriod19, SUM(OrgCurrentPeriod20) AS OrgCurrentPeriod20," & _
                                                            " SUM(OrgCurrentPeriod21) AS OrgCurrentPeriod21, SUM(OrgCurrentPeriod22) AS OrgCurrentPeriod22," & _
                                                            " SUM(OrgCurrentPeriod23) AS OrgCurrentPeriod23, SUM(OrgCurrentPeriod24) AS OrgCurrentPeriod24," & _
                                                            " SUM(ExPeriod14) AS ExPeriod14, SUM(ExPeriod15) AS ExPeriod15," & _
                                                            " SUM(ExPeriod16) AS ExPeriod16, SUM(ExPeriod17) AS ExPeriod17," & _
                                                            " SUM(ExPeriod18) AS ExPeriod18, SUM(ExPeriod19) AS ExPeriod19," & _
                                                            " SUM(ExPeriod20) AS ExPeriod20, SUM(ExPeriod21) AS ExPeriod21," & _
                                                            " SUM(ExPeriod22) AS ExPeriod22, SUM(ExPeriod23) AS ExPeriod23," & _
                                                            " SUM(ExPeriod24) AS ExPeriod24, SUM(RangePeriod) AS RangePeriod," & _
                                                            " SUM(PreviousPeriod) AS PreviousPeriod, SUM(PrevToDate) AS PrevToDate" & _
                                                            " FROM m02ChartOfAccounts A Inner Join m02GL B On A.GlID=B.GlID WHERE B.GlClass='COST OF GOODS SOLD' ")

        cls00Connection.UpdateData("UPDATE m02ChartOfAccounts SET CurrentYear=" & Val(GetDsValue(ds02COASls, "CurrentYear")) + Val(GetDsValue(ds02COACos, "CurrentYear")) & "," & _
                                                    "CurrentPeriod=" & Val(GetDsValue(ds02COASls, "CurrentPeriod")) + Val(GetDsValue(ds02COACos, "CurrentPeriod")) & "," & _
                                                    "CurrentOpening=" & Val(GetDsValue(ds02COASls, "CurrentOpening")) + Val(GetDsValue(ds02COACos, "CurrentOpening")) & "," & _
                                                    "CurrentPeriod01=" & Val(GetDsValue(ds02COASls, "CurrentPeriod01")) + Val(GetDsValue(ds02COACos, "CurrentPeriod01")) & "," & _
                                                    "CurrentPeriod02=" & Val(GetDsValue(ds02COASls, "CurrentPeriod02")) + Val(GetDsValue(ds02COACos, "CurrentPeriod02")) & "," & _
                                                    "CurrentPeriod03=" & Val(GetDsValue(ds02COASls, "CurrentPeriod03")) + Val(GetDsValue(ds02COACos, "CurrentPeriod03")) & "," & _
                                                    "CurrentPeriod04=" & Val(GetDsValue(ds02COASls, "CurrentPeriod04")) + Val(GetDsValue(ds02COACos, "CurrentPeriod04")) & "," & _
                                                    "CurrentPeriod05=" & Val(GetDsValue(ds02COASls, "CurrentPeriod05")) + Val(GetDsValue(ds02COACos, "CurrentPeriod05")) & "," & _
                                                    "CurrentPeriod06=" & Val(GetDsValue(ds02COASls, "CurrentPeriod06")) + Val(GetDsValue(ds02COACos, "CurrentPeriod06")) & "," & _
                                                    "CurrentPeriod07=" & Val(GetDsValue(ds02COASls, "CurrentPeriod07")) + Val(GetDsValue(ds02COACos, "CurrentPeriod07")) & "," & _
                                                    "CurrentPeriod08=" & Val(GetDsValue(ds02COASls, "CurrentPeriod08")) + Val(GetDsValue(ds02COACos, "CurrentPeriod08")) & "," & _
                                                    "CurrentPeriod09=" & Val(GetDsValue(ds02COASls, "CurrentPeriod09")) + Val(GetDsValue(ds02COACos, "CurrentPeriod09")) & "," & _
                                                    "CurrentPeriod10=" & Val(GetDsValue(ds02COASls, "CurrentPeriod10")) + Val(GetDsValue(ds02COACos, "CurrentPeriod10")) & "," & _
                                                    "CurrentPeriod11=" & Val(GetDsValue(ds02COASls, "CurrentPeriod11")) + Val(GetDsValue(ds02COACos, "CurrentPeriod11")) & "," & _
                                                    "CurrentPeriod12=" & Val(GetDsValue(ds02COASls, "CurrentPeriod12")) + Val(GetDsValue(ds02COACos, "CurrentPeriod12")) & "," & _
                                                    "ExPeriod01=" & Val(GetDsValue(ds02COASls, "ExPeriod01")) + Val(GetDsValue(ds02COACos, "ExPeriod01")) & "," & _
                                                    "ExPeriod02=" & Val(GetDsValue(ds02COASls, "ExPeriod02")) + Val(GetDsValue(ds02COACos, "ExPeriod02")) & "," & _
                                                    "ExPeriod03=" & Val(GetDsValue(ds02COASls, "ExPeriod03")) + Val(GetDsValue(ds02COACos, "ExPeriod03")) & "," & _
                                                    "ExPeriod04=" & Val(GetDsValue(ds02COASls, "ExPeriod04")) + Val(GetDsValue(ds02COACos, "ExPeriod04")) & "," & _
                                                    "ExPeriod05=" & Val(GetDsValue(ds02COASls, "ExPeriod05")) + Val(GetDsValue(ds02COACos, "ExPeriod05")) & "," & _
                                                    "ExPeriod06=" & Val(GetDsValue(ds02COASls, "ExPeriod06")) + Val(GetDsValue(ds02COACos, "ExPeriod06")) & "," & _
                                                    "ExPeriod07=" & Val(GetDsValue(ds02COASls, "ExPeriod07")) + Val(GetDsValue(ds02COACos, "ExPeriod07")) & "," & _
                                                    "ExPeriod08=" & Val(GetDsValue(ds02COASls, "ExPeriod08")) + Val(GetDsValue(ds02COACos, "ExPeriod08")) & "," & _
                                                    "ExPeriod09=" & Val(GetDsValue(ds02COASls, "ExPeriod09")) + Val(GetDsValue(ds02COACos, "ExPeriod09")) & "," & _
                                                    "ExPeriod10=" & Val(GetDsValue(ds02COASls, "ExPeriod10")) + Val(GetDsValue(ds02COACos, "ExPeriod10")) & "," & _
                                                    "ExPeriod11=" & Val(GetDsValue(ds02COASls, "ExPeriod11")) + Val(GetDsValue(ds02COACos, "ExPeriod11")) & "," & _
                                                    "ExPeriod12=" & Val(GetDsValue(ds02COASls, "ExPeriod12")) + Val(GetDsValue(ds02COACos, "ExPeriod12")) & "," & _
                                                    "CurrentPeriod13=" & Val(GetDsValue(ds02COASls, "CurrentPeriod13")) + Val(GetDsValue(ds02COACos, "CurrentPeriod13")) & "," & _
                                                    "ExPeriod00=" & Val(GetDsValue(ds02COASls, "ExPeriod00")) + Val(GetDsValue(ds02COACos, "ExPeriod00")) & "," & _
                                                    "ExPeriod13=" & Val(GetDsValue(ds02COASls, "ExPeriod13")) + Val(GetDsValue(ds02COACos, "ExPeriod13")) & "," & _
                                                    "OrgCurrentOpening=" & Val(GetDsValue(ds02COASls, "OrgCurrentOpening")) + Val(GetDsValue(ds02COACos, "OrgCurrentOpening")) & "," & _
                                                    "OrgCurrentPeriod01=" & Val(GetDsValue(ds02COASls, "OrgCurrentPeriod01")) + Val(GetDsValue(ds02COACos, "OrgCurrentPeriod01")) & "," & _
                                                    "OrgCurrentPeriod02=" & Val(GetDsValue(ds02COASls, "OrgCurrentPeriod02")) + Val(GetDsValue(ds02COACos, "OrgCurrentPeriod02")) & "," & _
                                                    "OrgCurrentPeriod03=" & Val(GetDsValue(ds02COASls, "OrgCurrentPeriod03")) + Val(GetDsValue(ds02COACos, "OrgCurrentPeriod03")) & "," & _
                                                    "OrgCurrentPeriod04=" & Val(GetDsValue(ds02COASls, "OrgCurrentPeriod04")) + Val(GetDsValue(ds02COACos, "OrgCurrentPeriod04")) & "," & _
                                                    "OrgCurrentPeriod05=" & Val(GetDsValue(ds02COASls, "OrgCurrentPeriod05")) + Val(GetDsValue(ds02COACos, "OrgCurrentPeriod05")) & "," & _
                                                    "OrgCurrentPeriod06=" & Val(GetDsValue(ds02COASls, "OrgCurrentPeriod06")) + Val(GetDsValue(ds02COACos, "OrgCurrentPeriod06")) & "," & _
                                                    "OrgCurrentPeriod07=" & Val(GetDsValue(ds02COASls, "OrgCurrentPeriod07")) + Val(GetDsValue(ds02COACos, "OrgCurrentPeriod07")) & "," & _
                                                    "OrgCurrentPeriod08=" & Val(GetDsValue(ds02COASls, "OrgCurrentPeriod08")) + Val(GetDsValue(ds02COACos, "OrgCurrentPeriod08")) & "," & _
                                                    "OrgCurrentPeriod09=" & Val(GetDsValue(ds02COASls, "OrgCurrentPeriod09")) + Val(GetDsValue(ds02COACos, "OrgCurrentPeriod09")) & "," & _
                                                    "OrgCurrentPeriod10=" & Val(GetDsValue(ds02COASls, "OrgCurrentPeriod10")) + Val(GetDsValue(ds02COACos, "OrgCurrentPeriod10")) & "," & _
                                                    "OrgCurrentPeriod11=" & Val(GetDsValue(ds02COASls, "OrgCurrentPeriod11")) + Val(GetDsValue(ds02COACos, "OrgCurrentPeriod11")) & "," & _
                                                    "OrgCurrentPeriod12=" & Val(GetDsValue(ds02COASls, "OrgCurrentPeriod12")) + Val(GetDsValue(ds02COACos, "OrgCurrentPeriod12")) & "," & _
                                                    "OrgCurrentPeriod13=" & Val(GetDsValue(ds02COASls, "OrgCurrentPeriod13")) + Val(GetDsValue(ds02COACos, "OrgCurrentPeriod13")) & "," & _
                                                    "CurrentPeriod14=" & Val(GetDsValue(ds02COASls, "CurrentPeriod14")) + Val(GetDsValue(ds02COACos, "CurrentPeriod14")) & "," & _
                                                    "CurrentPeriod15=" & Val(GetDsValue(ds02COASls, "CurrentPeriod15")) + Val(GetDsValue(ds02COACos, "CurrentPeriod15")) & "," & _
                                                    "CurrentPeriod16=" & Val(GetDsValue(ds02COASls, "CurrentPeriod16")) + Val(GetDsValue(ds02COACos, "CurrentPeriod16")) & "," & _
                                                    "CurrentPeriod17=" & Val(GetDsValue(ds02COASls, "CurrentPeriod17")) + Val(GetDsValue(ds02COACos, "CurrentPeriod17")) & "," & _
                                                    "CurrentPeriod18=" & Val(GetDsValue(ds02COASls, "CurrentPeriod18")) + Val(GetDsValue(ds02COACos, "CurrentPeriod18")) & "," & _
                                                    "CurrentPeriod19=" & Val(GetDsValue(ds02COASls, "CurrentPeriod19")) + Val(GetDsValue(ds02COACos, "CurrentPeriod19")) & "," & _
                                                    "CurrentPeriod20=" & Val(GetDsValue(ds02COASls, "CurrentPeriod20")) + Val(GetDsValue(ds02COACos, "CurrentPeriod20")) & "," & _
                                                    "CurrentPeriod21=" & Val(GetDsValue(ds02COASls, "CurrentPeriod21")) + Val(GetDsValue(ds02COACos, "CurrentPeriod21")) & "," & _
                                                    "CurrentPeriod22=" & Val(GetDsValue(ds02COASls, "CurrentPeriod22")) + Val(GetDsValue(ds02COACos, "CurrentPeriod22")) & "," & _
                                                    "CurrentPeriod23=" & Val(GetDsValue(ds02COASls, "CurrentPeriod23")) + Val(GetDsValue(ds02COACos, "CurrentPeriod23")) & "," & _
                                                    "CurrentPeriod24=" & Val(GetDsValue(ds02COASls, "CurrentPeriod24")) + Val(GetDsValue(ds02COACos, "CurrentPeriod24")) & "," & _
                                                    "OrgCurrentPeriod14=" & Val(GetDsValue(ds02COASls, "OrgCurrentPeriod14")) + Val(GetDsValue(ds02COACos, "OrgCurrentPeriod14")) & "," & _
                                                    "OrgCurrentPeriod15=" & Val(GetDsValue(ds02COASls, "OrgCurrentPeriod15")) + Val(GetDsValue(ds02COACos, "OrgCurrentPeriod15")) & "," & _
                                                    "OrgCurrentPeriod16=" & Val(GetDsValue(ds02COASls, "OrgCurrentPeriod16")) + Val(GetDsValue(ds02COACos, "OrgCurrentPeriod16")) & "," & _
                                                    "OrgCurrentPeriod17=" & Val(GetDsValue(ds02COASls, "OrgCurrentPeriod17")) + Val(GetDsValue(ds02COACos, "OrgCurrentPeriod17")) & "," & _
                                                    "OrgCurrentPeriod18=" & Val(GetDsValue(ds02COASls, "OrgCurrentPeriod18")) + Val(GetDsValue(ds02COACos, "OrgCurrentPeriod18")) & "," & _
                                                    "OrgCurrentPeriod19=" & Val(GetDsValue(ds02COASls, "OrgCurrentPeriod19")) + Val(GetDsValue(ds02COACos, "OrgCurrentPeriod19")) & "," & _
                                                    "OrgCurrentPeriod20=" & Val(GetDsValue(ds02COASls, "OrgCurrentPeriod20")) + Val(GetDsValue(ds02COACos, "OrgCurrentPeriod20")) & "," & _
                                                    "OrgCurrentPeriod21=" & Val(GetDsValue(ds02COASls, "OrgCurrentPeriod21")) + Val(GetDsValue(ds02COACos, "OrgCurrentPeriod21")) & "," & _
                                                    "OrgCurrentPeriod22=" & Val(GetDsValue(ds02COASls, "OrgCurrentPeriod22")) + Val(GetDsValue(ds02COACos, "OrgCurrentPeriod22")) & "," & _
                                                    "OrgCurrentPeriod23=" & Val(GetDsValue(ds02COASls, "OrgCurrentPeriod23")) + Val(GetDsValue(ds02COACos, "OrgCurrentPeriod23")) & "," & _
                                                    "OrgCurrentPeriod24=" & Val(GetDsValue(ds02COASls, "OrgCurrentPeriod24")) + Val(GetDsValue(ds02COACos, "OrgCurrentPeriod24")) & "," & _
                                                    "ExPeriod14=" & Val(GetDsValue(ds02COASls, "ExPeriod14")) + Val(GetDsValue(ds02COACos, "ExPeriod14")) & "," & _
                                                    "ExPeriod15=" & Val(GetDsValue(ds02COASls, "ExPeriod15")) + Val(GetDsValue(ds02COACos, "ExPeriod15")) & "," & _
                                                    "ExPeriod16=" & Val(GetDsValue(ds02COASls, "ExPeriod16")) + Val(GetDsValue(ds02COACos, "ExPeriod16")) & "," & _
                                                    "ExPeriod17=" & Val(GetDsValue(ds02COASls, "ExPeriod17")) + Val(GetDsValue(ds02COACos, "ExPeriod17")) & "," & _
                                                    "ExPeriod18=" & Val(GetDsValue(ds02COASls, "ExPeriod18")) + Val(GetDsValue(ds02COACos, "ExPeriod18")) & "," & _
                                                    "ExPeriod19=" & Val(GetDsValue(ds02COASls, "ExPeriod19")) + Val(GetDsValue(ds02COACos, "ExPeriod19")) & "," & _
                                                    "ExPeriod20=" & Val(GetDsValue(ds02COASls, "ExPeriod20")) + Val(GetDsValue(ds02COACos, "ExPeriod20")) & "," & _
                                                    "ExPeriod21=" & Val(GetDsValue(ds02COASls, "ExPeriod21")) + Val(GetDsValue(ds02COACos, "ExPeriod21")) & "," & _
                                                    "ExPeriod22=" & Val(GetDsValue(ds02COASls, "ExPeriod22")) + Val(GetDsValue(ds02COACos, "ExPeriod22")) & "," & _
                                                    "ExPeriod23=" & Val(GetDsValue(ds02COASls, "ExPeriod23")) + Val(GetDsValue(ds02COACos, "ExPeriod23")) & "," & _
                                                    "ExPeriod24=" & Val(GetDsValue(ds02COASls, "ExPeriod24")) + Val(GetDsValue(ds02COACos, "ExPeriod24")) & "," & _
                                                    "RangePeriod=" & Val(GetDsValue(ds02COASls, "RangePeriod")) + Val(GetDsValue(ds02COACos, "RangePeriod")) & "," & _
                                                    "PreviousPeriod=" & Val(GetDsValue(ds02COASls, "PreviousPeriod")) + Val(GetDsValue(ds02COACos, "PreviousPeriod")) & "," & _
                                                    "PrevToDate=" & Val(GetDsValue(ds02COASls, "PrevToDate")) + Val(GetDsValue(ds02COACos, "PrevToDate")) & " " & _
                                                    "WHERE GP=1")

    End Sub

    'finish wenkai rewrited '/-- Andrew 311007 1801 ST200710-000052 'NEW function for COAGroup_Process 'Cater for m02COAGroup & m02COAGroupDet
    Sub COAGroup_Process(ByVal pPeriod As String, ByVal pTable As String, Optional ByVal pFromMod As String = "")
        Try
            Dim lDs02Coa As New DataSet
            Dim lSqlStr As String
            Dim x As Integer, lDetailExist As Boolean

            lSqlStr = ""
            lDetailExist = True
            lDs02Coa = cls00Connection.getDataSet("SELECT * FROM " & pTable & " ", vpConnStr)
            With lDs02Coa.Tables(0)

                '[/ANDREW] 210109 2021 ST200901-000006 Checking for EOF to avoid err msg during processing.
                If .Rows.Count <= 0 Then Exit Sub '[ANDREW/] ST0901-06
                '/-- Andrew 051107 1218 ST200710-000052 'Checking to indicate whether need to prompt form
                Dim f00Prompt As New f00Prompt
                If pFromMod = "" Then
                    'Display the information
                    f00Prompt.Enabled = False
                    f00Prompt.BtnYes.Visible = False
                    f00Prompt.btnNo.Visible = False
                    f00Prompt.Text = "Processing"
                    f00Prompt.Show()
                    Windows.Forms.Application.DoEvents()
                End If

                For i = 0 To .Rows.Count - 1
                    Dim DblCurrentYear As Double = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentYear))
                    Dim DblCurrentOpening As Double = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentOpening))
                    Dim dblCurrentPeriod As Double = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod))

                    DblCurrentYear = 0
                    dblCurrentPeriod = 0

                    f00Prompt.Text = "Ledger Code" & vbCrLf & vbCrLf & cls00Regional.Nothing_toString(.Rows(i)!ledgerCode)
                    Select Case Val(Right(pPeriod, 2))
                        Case 1
                            dblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod01))
                        Case 2
                            dblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod02))
                        Case 3
                            dblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod03))
                        Case 4
                            dblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod04))
                        Case 5
                            dblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod05))
                        Case 6
                            dblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod06))
                        Case 7
                            dblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod07))
                        Case 8
                            dblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod08))
                        Case 9
                            dblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod09))
                        Case 10
                            dblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod10))
                        Case 11
                            dblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod11))
                        Case 12
                            dblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod12))
                        Case 13
                            dblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod13))
                        Case 14
                            dblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod14))
                        Case 15
                            dblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod15))
                        Case 16
                            dblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod16))
                        Case 17
                            dblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod17))
                        Case 18
                            dblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod18))
                        Case 19
                            dblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod19))
                        Case 20
                            dblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod20))
                        Case 21
                            dblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod21))
                        Case 22
                            dblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod22))
                        Case 23
                            dblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod23))
                        Case 24
                            dblCurrentPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod24))
                    End Select

                    Dim DBlPreviousPeriod As Double = Format2Value(cls00Regional.Nothing_toString(.Rows(i)!PreviousPeriod))
                    Select Case Val(Right(pPeriod - 1, 2)) '[ANDREW] 300808 1042 ST200808-000107
                        Case 0
                            DBlPreviousPeriod = 0
                        Case 1
                            DBlPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod01))
                        Case 2
                            DBlPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod02))
                        Case 3
                            DBlPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod03))
                        Case 4
                            DBlPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod04))
                        Case 5
                            DBlPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod05))
                        Case 6
                            DBlPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod06))
                        Case 7
                            DBlPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod07))
                        Case 8
                            DBlPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod08))
                        Case 9
                            DBlPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod09))
                        Case 10
                            DBlPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod10))
                        Case 11
                            DBlPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod11))
                        Case 12
                            DBlPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod12))
                        Case 13
                            DBlPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod13))
                        Case 14
                            DBlPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod14))
                        Case 15
                            DBlPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod15))
                        Case 16
                            DBlPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod16))
                        Case 17
                            DBlPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod17))
                        Case 18
                            DBlPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod18))
                        Case 19
                            DBlPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod19))
                        Case 20
                            DBlPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod20))
                        Case 21
                            DBlPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod21))
                        Case 22
                            DBlPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod22))
                        Case 23
                            DBlPreviousPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod23))
                    End Select

                    Dim DBlBeforePrevPeriod As Double = 0
                    If pTable = "m02COAGroupDet" Then
                        DBlBeforePrevPeriod = Format2Value(cls00Regional.Nothing_toString(.Rows(i)!BeforePrevPeriod))
                        Select Case Val(Right(pPeriod - 2, 2))
                            Case 0
                                DBlBeforePrevPeriod = 0
                            Case 1
                                DBlBeforePrevPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod01))
                            Case 2
                                DBlBeforePrevPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod02))
                            Case 3
                                DBlBeforePrevPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod03))
                            Case 4
                                DBlBeforePrevPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod04))
                            Case 5
                                DBlBeforePrevPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod05))
                            Case 6
                                DBlBeforePrevPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod06))
                            Case 7
                                DBlBeforePrevPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod07))
                            Case 8
                                DBlBeforePrevPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod08))
                            Case 9
                                DBlBeforePrevPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod09))
                            Case 10
                                DBlBeforePrevPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod10))
                            Case 11
                                DBlBeforePrevPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod11))
                            Case 12
                                DBlBeforePrevPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod12))
                            Case 13
                                DBlBeforePrevPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod13))
                            Case 14
                                DBlBeforePrevPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod14))
                            Case 15
                                DBlBeforePrevPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod15))
                            Case 16
                                DBlBeforePrevPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod16))
                            Case 17
                                DBlBeforePrevPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod17))
                            Case 18
                                DBlBeforePrevPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod18))
                            Case 19
                                DBlBeforePrevPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod19))
                            Case 20
                                DBlBeforePrevPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod20))
                            Case 21
                                DBlBeforePrevPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod21))
                            Case 22
                                DBlBeforePrevPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod22))
                            Case 23
                                DBlBeforePrevPeriod = Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod23))
                        End Select
                    End If

                    If Val(Right(pPeriod, 2)) >= 1 Then
                        DblCurrentYear = Math.Round(DblCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod01)) + vpMini, 2)
                    End If

                    If Val(Right(pPeriod, 2)) >= 2 Then
                        DblCurrentYear = Math.Round(DblCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod02)) + vpMini, 2)
                    End If

                    If Val(Right(pPeriod, 2)) >= 3 Then
                        DblCurrentYear = Math.Round(DblCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod03)) + vpMini, 2)
                    End If

                    If Val(Right(pPeriod, 2)) >= 4 Then
                        DblCurrentYear = Math.Round(DblCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod04)) + vpMini, 2)
                    End If

                    If Val(Right(pPeriod, 2)) >= 5 Then
                        DblCurrentYear = Math.Round(DblCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod05)) + vpMini, 2)
                    End If

                    If Val(Right(pPeriod, 2)) >= 6 Then
                        DblCurrentYear = Math.Round(DblCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod06)) + vpMini, 2)
                    End If

                    If Val(Right(pPeriod, 2)) >= 7 Then
                        DblCurrentYear = Math.Round(DblCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod07)) + vpMini, 2)
                    End If

                    If Val(Right(pPeriod, 2)) >= 8 Then
                        DblCurrentYear = Math.Round(DblCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod08)) + vpMini, 2)
                    End If

                    If Val(Right(pPeriod, 2)) >= 9 Then
                        DblCurrentYear = Math.Round(DblCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod09)) + vpMini, 2)
                    End If

                    If Val(Right(pPeriod, 2)) >= 10 Then
                        DblCurrentYear = Math.Round(DblCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod10)) + vpMini, 2)
                    End If

                    If Val(Right(pPeriod, 2)) >= 11 Then
                        DblCurrentYear = Math.Round(DblCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod11)) + vpMini, 2)
                    End If

                    If Val(Right(pPeriod, 2)) >= 12 Then
                        DblCurrentYear = Math.Round(DblCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod12)) + vpMini, 2)
                    End If

                    If Val(Right(pPeriod, 2)) >= 13 Then
                        DblCurrentYear = Math.Round(DblCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod13)) + vpMini, 2)
                    End If

                    If Val(Right(pPeriod, 2)) >= 14 Then
                        DblCurrentYear = Math.Round(DblCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod14)) + vpMini, 2)
                    End If

                    If Val(Right(pPeriod, 2)) >= 15 Then
                        DblCurrentYear = Math.Round(DblCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod15)) + vpMini, 2)
                    End If

                    If Val(Right(pPeriod, 2)) >= 16 Then
                        DblCurrentYear = Math.Round(DblCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod16)) + vpMini, 2)
                    End If

                    If Val(Right(pPeriod, 2)) >= 17 Then
                        DblCurrentYear = Math.Round(DblCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod17)) + vpMini, 2)
                    End If

                    If Val(Right(pPeriod, 2)) >= 18 Then
                        DblCurrentYear = Math.Round(DblCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod18)) + vpMini, 2)
                    End If

                    If Val(Right(pPeriod, 2)) >= 19 Then
                        DblCurrentYear = Math.Round(DblCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod19)) + vpMini, 2)
                    End If

                    If Val(Right(pPeriod, 2)) >= 20 Then
                        DblCurrentYear = Math.Round(DblCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod20)) + vpMini, 2)
                    End If

                    If Val(Right(pPeriod, 2)) >= 21 Then
                        DblCurrentYear = Math.Round(DblCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod21)) + vpMini, 2)
                    End If

                    If Val(Right(pPeriod, 2)) >= 22 Then
                        DblCurrentYear = Math.Round(DblCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod22)) + vpMini, 2)
                    End If

                    If Val(Right(pPeriod, 2)) >= 23 Then
                        DblCurrentYear = Math.Round(DblCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod23)) + vpMini, 2)
                    End If

                    If Val(Right(pPeriod, 2)) >= 24 Then
                        DblCurrentYear = Math.Round(DblCurrentYear + Val(cls00Regional.Nothing_toString(.Rows(i)!CurrentPeriod24)) + vpMini, 2)
                    End If

                    DblCurrentYear = DblCurrentOpening + DblCurrentYear
                    '[ANDREW] 020908 1146 ST200809-000006 To get the Previous To Date amount for the Ledger Group _
                    '**Amt up to Previous period is the Amt up to Current period less the amt of current period



                    Dim dblPrevToDate As Double = Val(cls00Regional.Nothing_toString(.Rows(i)!PrevToDate))
                    dblPrevToDate = DblCurrentYear - dblCurrentPeriod

                    If pTable = "m02COAGroupDet" Then
                        If cls00Connection.UpdateData("update " & pTable & " set PrevToDate=" & dblPrevToDate & ",CurrentYear=" & DblCurrentYear & ",PreviousPeriod=" & DBlPreviousPeriod & ",BeforePrevPeriod=" & DBlBeforePrevPeriod & ",CurrentOpening=" & DblCurrentOpening & ",CurrentPeriod=" & dblCurrentPeriod & " where code=" & cls00Regional.Nothing_toString(.Rows(i)!code) & " ", vpConnStr) = False Then MsgBox("update error")
                    Else
                        If cls00Connection.UpdateData("update " & pTable & " set PrevToDate=" & dblPrevToDate & ",CurrentYear=" & DblCurrentYear & ",PreviousPeriod=" & DBlPreviousPeriod & ",CurrentOpening=" & DblCurrentOpening & ",CurrentPeriod=" & dblCurrentPeriod & " where code=" & cls00Regional.Nothing_toString(.Rows(i)!code) & " ", vpConnStr) = False Then MsgBox("update error")
                    End If
                    Windows.Forms.Application.DoEvents()
                Next i

                'Check if there is Group for a particular Ledger
                If cls00Regional.Nothing_toString(lDs02Coa.Tables(0).Rows(0)!GroupID) <> "" Or Not lDs02Coa.Tables(0).Rows(0)!GroupID Is Nothing Then
                    lSqlStr = "AND " & pTable & ".LedgerCode = m02ChartOfAccounts.LedgerCode "

                    If UCase(pTable) = UCase("m02COAGroupdet") Then
                        'Check if there is Detail for a particular Group
                        If cls00Regional.Nothing_toString(lDs02Coa.Tables(0).Rows(0)!DetailID) <> "" Or Not lDs02Coa.Tables(0).Rows(0)!DetailID Is Nothing Then
                            lSqlStr = lSqlStr & "AND " & pTable & ".GroupID = m02COAGroup.GroupID "
                        Else
                            lDetailExist = False
                        End If
                    Else
                        lDetailExist = False
                    End If
                End If

                If cls00Connection.UpdateData("DELETE m02GlTransaction WHERE TransSubReference = 'EXVALUATION'", vpConnStr) = False Then MsgBox("delete error!")

                If cls00Connection.UpdateData("UPDATE " & pTable & " SET CurrentPeriod" & Right(pPeriod, 2) & " = 0 " & _
                  "WHERE CurrentPeriod" & Right(pPeriod, 2) & " IS NULL", vpConnStr) = False Then MsgBox("update error!")

                '[ANDREW] 300808 1252 ST200808-000107 Set PreviousPeriod to 0 when the value is NULL
                If cls00Connection.UpdateData("UPDATE " & pTable & " SET PreviousPeriod = 0 WHERE PreviousPeriod IS NULL ", vpConnStr) = False Then MsgBox("update error!")
                If pTable = "m02COAGroupDet" Then
                    If cls00Connection.UpdateData("UPDATE " & pTable & " SET BeforePrevPeriod = 0 WHERE BeforePrevPeriod IS NULL ", vpConnStr) = False Then MsgBox("update error!")
                End If

                'Check if there is Detail for a particular Group
                If cls00Regional.Nothing_toString(lDs02Coa.Tables(0).Rows(0)!GroupID) <> "" Or Not lDs02Coa.Tables(0).Rows(0)!GroupID Is Nothing Then
                    If lDetailExist = False Then
                        'Update CurrentPeriod amount for Group
                        If cls00Connection.UpdateData("UPDATE " & pTable & " SET CurrentPeriod = " & _
                          "(SELECT SUM(" & pTable & ".CurrentPeriod" & Right(pPeriod, 2) & ") " & _
                          "FROM " & pTable & ", m02ChartOfAccounts, m02Gl " & _
                          "WHERE m02ChartOfAccounts.GlId = m02Gl.GlId " & _
                          "AND LEFT (m02Gl.Sequence,2) = 'PL' " & lSqlStr & ") " & _
                          "WHERE LedgerCode = '" & vppLedgerRetainEarning & "' ", vpConnStr) = False Then MsgBox("update error!")

                        If Right(pPeriod, 2) <> "01" Then '[ANDREW] 300808 1047 ST200808-000107
                            'Set PreviousPeriod amt for the processing month not 01 for COA Group
                            If cls00Connection.UpdateData("UPDATE " & pTable & " SET PreviousPeriod = " _
                                & "(SELECT SUM(" & pTable & ".CurrentPeriod" & Right(pPeriod - 1, 2) & ") " _
                                & "FROM " & pTable & ", m02ChartOfAccounts, m02Gl " _
                                & "WHERE m02ChartOfAccounts.GlId = m02Gl.GlId " _
                                & "AND LEFT (m02Gl.Sequence,2) = 'PL' " & lSqlStr & ") " _
                                & "WHERE LedgerCode = '" & vppLedgerRetainEarning & "' ", vpConnStr) = False Then MsgBox("update error!")

                            If pTable = "m02COAGroupDet" Then
                                If Right(pPeriod, 2) <> "02" Then
                                    If cls00Connection.UpdateData("UPDATE " & pTable & " SET BeforePrevPeriod = " _
                                        & "(SELECT SUM(" & pTable & ".CurrentPeriod" & Right(pPeriod - 2, 2) & ") " _
                                        & "FROM " & pTable & ", m02ChartOfAccounts, m02Gl " _
                                        & "WHERE m02ChartOfAccounts.GlId = m02Gl.GlId " _
                                        & "AND LEFT (m02Gl.Sequence,2) = 'PL' " & lSqlStr & ") " _
                                        & "WHERE LedgerCode = '" & vppLedgerRetainEarning & "' ", vpConnStr) = False Then MsgBox("update error!")
                                End If
                            End If
                        End If

                    Else
                        'Update CurrentPeriod amount for Detail
                        If cls00Connection.UpdateData("UPDATE " & pTable & " SET CurrentPeriod = " & _
                          "(SELECT SUM(" & pTable & ".CurrentPeriod" & Right(pPeriod, 2) & ") " & _
                          "FROM " & pTable & ", m02ChartOfAccounts, m02Gl, m02COAGroup " & _
                          "WHERE m02ChartOfAccounts.GlId = m02Gl.GlId " & _
                          "AND LEFT (m02Gl.Sequence,2) = 'PL' " & lSqlStr & ") " & _
                          "WHERE LedgerCode = '" & vppLedgerRetainEarning & "' ", vpConnStr) = False Then MsgBox("update error!")

                        If Right(pPeriod, 2) <> "01" Then '[ANDREW] 300808 1047 ST200808-000107

                            'Set PreviousPeriod amt for the processing month not 01 for COA Group Det
                            If cls00Connection.UpdateData("UPDATE " & pTable & " SET PreviousPeriod = " _
                                & "(SELECT SUM(" & pTable & ".CurrentPeriod" & Right(pPeriod - 1, 2) & ") " _
                                & "FROM " & pTable & ", m02ChartOfAccounts, m02Gl, m02COAGroup " _
                                & "WHERE m02ChartOfAccounts.GlId = m02Gl.GlId " _
                                & "AND LEFT (m02Gl.Sequence,2) = 'PL' " & lSqlStr & ") " _
                                & "WHERE LedgerCode = '" & vppLedgerRetainEarning & "' ", vpConnStr) = False Then MsgBox("update error!")

                            If pTable = "m02COAGroupDet" Then
                                If Right(pPeriod, 2) <> "02" Then
                                    If cls00Connection.UpdateData("UPDATE " & pTable & " SET BeforePrevPeriod = " _
                                        & "(SELECT SUM(" & pTable & ".CurrentPeriod" & Right(pPeriod - 2, 2) & ") " _
                                        & "FROM " & pTable & ", m02ChartOfAccounts, m02Gl, m02COAGroup " _
                                        & "WHERE m02ChartOfAccounts.GlId = m02Gl.GlId " _
                                        & "AND LEFT (m02Gl.Sequence,2) = 'PL' " & lSqlStr & ") " _
                                        & "WHERE LedgerCode = '" & vppLedgerRetainEarning & "' ", vpConnStr) = False Then MsgBox("update error!")
                                End If
                            End If
                        End If
                    End If
                End If

                For x = 1 To Val(Right(pPeriod, 2))
                    If cls00Connection.UpdateData("UPDATE " & pTable & " " & _
                      "SET CurrentPeriod" & Format(Val(Str(x)), "00") & " = 0 " & _
                      "WHERE CurrentPeriod" & Format(Val(Str(x)), "00") & " IS NULL", vpConnStr) = False Then MsgBox("update error!")

                    'Check if there is Detail for a particular Group
                    If cls00Regional.Nothing_toString(lDs02Coa.Tables(0).Rows(0)!GroupID) <> "" Or Not lDs02Coa.Tables(0).Rows(0)!GroupID Is Nothing Then
                        If lDetailExist = False Then
                            'Update CurrentYear amount for Group
                            If cls00Connection.UpdateData("UPDATE " & pTable & " " & _
                              "SET CurrentYear = CurrentYear + " & _
                              "(SELECT SUM(" & pTable & ".CurrentPeriod" & Format(Val(Str(x)), "00") & ") " & _
                              "FROM " & pTable & ", m02ChartOfAccounts, m02Gl " & _
                              "WHERE m02ChartOfAccounts.GlId = m02Gl.GlId " & _
                              "AND LEFT (m02Gl.Sequence,2) = 'PL' " & lSqlStr & ") " & _
                              "WHERE LedgerCode = '" & vppLedgerRetainEarning & "' ", vpConnStr) = False Then MsgBox("update error!")
                        Else
                            'Update CurrentYear amount for Detail
                            If cls00Connection.UpdateData("UPDATE " & pTable & " " & _
                              "SET CurrentYear = CurrentYear + " & _
                              "(SELECT SUM(" & pTable & ".CurrentPeriod" & Format(Val(Str(x)), "00") & ") " & _
                              "FROM " & pTable & ", m02ChartOfAccounts, m02Gl, m02COAGroup " & _
                              "WHERE m02ChartOfAccounts.GlId = m02Gl.GlId " & _
                              "AND LEFT (m02Gl.Sequence,2) = 'PL' " & lSqlStr & ") " & _
                              "WHERE LedgerCode = '" & vppLedgerRetainEarning & "' ", vpConnStr) = False Then MsgBox("update error!")
                        End If
                    End If
                Next x

                If cls00Connection.UpdateData("UPDATE m07Parameter SET Value = '" & pPeriod & "' " & _
                  "WHERE Name = 'PERIOD-LAST-PROCESS' ", vpConnStr) = False Then MsgBox("update error!")

                vppPeriodLastProcess = pPeriod

                lDs02Coa.Clear()
                lDs02Coa.Dispose()
                f00Prompt.Close()
                f00Prompt.Dispose()
                Windows.Forms.Application.DoEvents()
            End With
        Catch ex As Exception
            MsgBox("<z02COA.Coa_Process> " & ex.Message)
        End Try
    End Sub   ' --/

    Function COA_LedgerName(ByVal pLedgerCode As String, ByVal pSubLedgerCode As String) As String
        Try
            Dim dsTemp As New DataSet

            dsTemp = cls00Connection.getDataSet("SELECT LedgerName FROM m02ChartOfAccounts " & _
                    "  WHERE LedgerCode = '" & cls00Regional.String_Filter(pLedgerCode) & "' " & _
                    "  AND   SubLedgerCode = '" & cls00Regional.String_Filter(pSubLedgerCode) & "' ")

            If RowCount(dsTemp) = 0 Then
                COA_LedgerName = ""
            Else
                COA_LedgerName = GetDsValue(dsTemp, "LedgerName")
            End If

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            COA_LedgerName = ""
            Throw ex
        End Try
    End Function

    Function COA_GST(ByVal pLedgerCode As String, ByVal pSubLedgerCode As String) As String
        Try

            Using dsTemp = cls00Connection.getDataSet("SELECT GST FROM m02ChartOfAccounts " &
                    "  WHERE LedgerCode = '" & cls00Regional.String_Filter(pLedgerCode) & "' " &
                    "  AND   SubLedgerCode = '" & cls00Regional.String_Filter(pSubLedgerCode) & "' ")

                If RowCount(dsTemp) = 0 Then
                    COA_GST = 1
                Else
                    COA_GST = GetDsValue(dsTemp, "GST")
                End If

            End Using
        Catch ex As Exception
            COA_GST = ""
            Throw ex
        End Try
    End Function


    'finish wenkai rewrited
    Public Sub Account_History()
        Try
            If cls00Connection.UpdateData("DELETE FROM m02HistoryCoA WHERE AccYear = '" & vppPeriodCurYear & "' ", vpConnStr) = False Then
                MsgBox("delete error!")
            End If

            Dim LScopy As String, LSsql As String
            LScopy = " LedgerCode,SubLedgerCode,InternalBranch,GlId,LedgerName,Currency,Gst,CurrentOpening," &
                "CurrentPeriod01,CurrentPeriod02,CurrentPeriod03,CurrentPeriod04,CurrentPeriod05,CurrentPeriod06," &
                "CurrentPeriod07,CurrentPeriod08,CurrentPeriod09,CurrentPeriod10,CurrentPeriod11,CurrentPeriod12," &
                "CurrentPeriod13,CurrentPeriod14,CurrentPeriod15,CurrentPeriod16,CurrentPeriod17,CurrentPeriod18," &
                "CurrentPeriod19,CurrentPeriod20,CurrentPeriod21,CurrentPeriod22,CurrentPeriod23,CurrentPeriod24 "
            LScopy = LScopy & ",RptLevel,ControlAccount,RetainEarning,LedgerReport,Revaluation,CurrentYear,CurrentPeriod," & _
                "ExPeriod00,ExPeriod01,ExPeriod02,ExPeriod03,ExPeriod04,ExPeriod05,ExPeriod06,ExPeriod07,ExPeriod08,ExPeriod09," & _
                "ExPeriod10,ExPeriod11,ExPeriod12,ExPeriod13,ExPeriod14,ExPeriod15,ExPeriod16,ExPeriod17,ExPeriod18,ExPeriod19," & _
                "ExPeriod20,ExPeriod21,ExPeriod22,ExPeriod23,ExPeriod24,OrgCurrentOpening,OrgCurrentPeriod01,OrgCurrentPeriod02," & _
                "OrgCurrentPeriod03,OrgCurrentPeriod04,OrgCurrentPeriod05,OrgCurrentPeriod06,OrgCurrentPeriod07,OrgCurrentPeriod08," & _
                "OrgCurrentPeriod09,OrgCurrentPeriod10,OrgCurrentPeriod11,OrgCurrentPeriod12,OrgCurrentPeriod13,OrgCurrentPeriod14," & _
                "OrgCurrentPeriod15,OrgCurrentPeriod16,OrgCurrentPeriod17,OrgCurrentPeriod18,OrgCurrentPeriod19,OrgCurrentPeriod20," & _
                "OrgCurrentPeriod21,OrgCurrentPeriod22,OrgCurrentPeriod23,OrgCurrentPeriod24,StaffID,RptCode,EntryDate,RangePeriod," & _
                "PreviousPeriod,PrevToDate,GstRevenue,SubTaxCode,LastAddEdit,lastaddeditstaff "

            If cls00Connection.UpdateData("INSERT INTO m02HistoryCoA (AccYear," & LScopy & ") " & _
                "SELECT '" & vppPeriodCurYear & "'," & LScopy & " FROM m02ChartOfAccounts ", vpConnStr) = False Then MsgBox("insert error!")

            '[/ANDREW] 310309 1734 ST0903-37
            'COA Group
            LSsql = "DELETE FROM m02HistoryCOAGroup WHERE AccYear = '" & vppPeriodCurYear & "' "
            If cls00Connection.UpdateData(LSsql, vpConnStr) = False Then MsgBox("delete error!")
            LScopy = " LedgerCode,SubLedgerCode,GroupID,GroupName,CurrentOpening," & _
                "CurrentPeriod01,CurrentPeriod02,CurrentPeriod03,CurrentPeriod04,CurrentPeriod05,CurrentPeriod06," & _
                "CurrentPeriod07,CurrentPeriod08,CurrentPeriod09,CurrentPeriod10,CurrentPeriod11,CurrentPeriod12," & _
                "CurrentPeriod13,CurrentPeriod14,CurrentPeriod15,CurrentPeriod16,CurrentPeriod17,CurrentPeriod18," & _
                "CurrentPeriod19,CurrentPeriod20,CurrentPeriod21,CurrentPeriod22,CurrentPeriod23,CurrentPeriod24 "
            LSsql = "INSERT INTO m02HistoryCOAGroup (AccYear," & LScopy & ") " & _
                    "SELECT '" & vppPeriodCurYear & "'," & LScopy & " FROM m02COAGroup "
            If cls00Connection.UpdateData(LSsql, vpConnStr) = False Then MsgBox("insert error!")

            'COA Group Details
            LSsql = "DELETE FROM m02HistoryCOAGroupDet WHERE AccYear = '" & vppPeriodCurYear & "' "
            If cls00Connection.UpdateData(LSsql, vpConnStr) = False Then MsgBox("delete error!")
            LScopy = " LedgerCode,SubLedgerCode,GroupID,DetailID,DetailName,CurrentOpening," & _
                "CurrentPeriod01,CurrentPeriod02,CurrentPeriod03,CurrentPeriod04,CurrentPeriod05,CurrentPeriod06," & _
                "CurrentPeriod07,CurrentPeriod08,CurrentPeriod09,CurrentPeriod10,CurrentPeriod11,CurrentPeriod12," & _
                "CurrentPeriod13,CurrentPeriod14,CurrentPeriod15,CurrentPeriod16,CurrentPeriod17,CurrentPeriod18," & _
                "CurrentPeriod19,CurrentPeriod20,CurrentPeriod21,CurrentPeriod22,CurrentPeriod23,CurrentPeriod24 "
            LSsql = "INSERT INTO m02HistoryCOAGroupDet (AccYear," & LScopy & ") " & _
                    "SELECT '" & vppPeriodCurYear & "'," & LScopy & " FROM m02COAGroupDet "
            If cls00Connection.UpdateData(LSsql, vpConnStr) = False Then MsgBox("INSERT error!") '[ANDREW/] ST0903-37
        Catch ex As Exception
            MsgBox("<z02COA.Account_History> " & ex.Message)
        End Try
    End Sub

    Public Function m02RefMonitor_getMostSimilarRefMonitor(ByVal pRefType As String, Optional ByVal pAccType As String = "") As String
        m02RefMonitor_getMostSimilarRefMonitor = ""

        Dim dsTmp As DataSet = New DataSet
        Try

            Dim strSql As String = "Select * from m02RefMonitor where 1=1 "
            If pAccType <> "" Then
                strSql = strSql & " And " & pAccType & "=1"
            End If

            For i = 0 To pRefType.Length
                dsTmp = cls00Connection.getDataSet(strSql & " And RefType like '%" & cls00Regional.String_Filter(Strings.Left(pRefType, pRefType.Length - i)) & "%'")
                If RowCount(dsTmp) > 0 Then
                    m02RefMonitor_getMostSimilarRefMonitor = Strings.Left(pRefType, pRefType.Length - i)
                    Exit For
                End If
            Next
        Catch ex As Exception
            MsgBox("<z02COA.m02RefMonitor_getMostSimilarRefMonitor> " & ex.Message)
        Finally
            dsTmp.Clear()
            dsTmp.Dispose()
        End Try
    End Function

    Public Function m02COA_NotAllowSaveForControlAccount(pLedgerCode As String, pSubLedgerCode As String, pPrompt As Boolean) As Boolean
        If vppNotAllowSaveForControlAccount Then
            Using ds = cls00Connection.getDataSet("Select * from m02ChartOfAccounts where LedgerCode='" & pLedgerCode & "' And SubLedgerCode='" & pSubLedgerCode & "' and ControlAccount=1 ")
                If RowCount(ds) > 0 Then
                    If pPrompt Then
                        MsgBox("Not allow save for Control Account!", vbCritical)
                    End If
                    Return True
                End If
            End Using
        End If
        Return False
    End Function
End Class
