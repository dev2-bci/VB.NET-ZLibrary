Option Explicit On
Imports System.Data.SqlClient
Imports ZSelection
Imports System.Windows.Forms

Public Class z02Bank
    'finish
    Function Bank_Transaction(ByVal vBankId As String, _
                     ByVal vAction As String, _
                     ByVal vModule As String, _
                     ByVal vCalPeriod As String, _
                     ByVal vGlPeriod As String, _
                     ByVal vTransDate As Date, _
                     ByVal vReference As String, _
                     ByVal vCheque As String, _
                     ByVal vPayee As String, _
                     ByVal vChequeCurrency As String, _
                     ByVal vChequeAmount As Double, _
                     ByVal vBankAmount As Double, _
                     ByVal vBaseAmount As Double, _
                     Optional ByVal vComments As String = "", Optional ByVal FixBankDate As Boolean = False, _
                     Optional ByVal pNoPrompt As Boolean = False, Optional ByVal vDocuDate As String = "", Optional ByVal vBatchNo As String = "", Optional ByRef vFinalBank As String = "") As Boolean
        '// NEED TO CHANGE Bank_Trans_Add
        Bank_Transaction = False
        Try
            Dim vSqlStr As String = ""
            Dim vLedgerBalance As Double = 0
            Dim vDs02BankLedger As New DataSet


            vpChq = vCheque
            vpChqCurr = vChequeCurrency
            vpChqAmt = vChequeAmount

            If vpBankDate = Date.MinValue Then
                If vppDefBankDateAsDocDate And IsDate(vDocuDate) Then
                    vpBankDate = CDate(vDocuDate).ToString("dd/MM/yyyy")
                Else
                    vpBankDate = FormatDateTime(Date.Today)
                End If
            End If

            Dim vFinalBankid As String = "", vUseFinalBankid As Boolean = False '[chengwenkai]ST201306-2 1607 03062013 PNLY FOR RECV BANK IN USE THIS NEW SCREEN ,BECAUSE UNDEPOSITED BANK FEATURE
            If pNoPrompt = False Then
                vpGlobalFinalBank = ""
                If vModule = "RECV" And vAction = "B" And cls02bank.Bank_TempBank(vBankId) Then '[chengwenkai]ST201306-2 1607 03062013 PNLY FOR RECV BANK IN USE THIS NEW SCREEN ,BECAUSE UNDEPOSITED BANK FEATURE
                    Dim f02BankInTempBank As New f02BankInTempBank
                    f02BankInTempBank.vDocuDate = vDocuDate
                    If FixBankDate = False Then
                        f02BankInTempBank.mskBankDate.Enabled = True
                    Else
                        f02BankInTempBank.mskBankDate.Enabled = False
                    End If
                    f02BankInTempBank.ShowDialog()

                    If vpBankInOut = False Then
                        Bank_Transaction = False
                        Exit Function
                    Else
                        vUseFinalBankid = True '[chengwenkai]ST201306-2 1607 03062013 PNLY FOR RECV BANK IN USE THIS NEW SCREEN ,BECAUSE UNDEPOSITED BANK FEATURE
                        vFinalBankid = vpGlobalFinalBank '[chengwenkai]ST201306-2 1607 03062013 PNLY FOR RECV BANK IN USE THIS NEW SCREEN ,BECAUSE UNDEPOSITED BANK FEATURE
                    End If
                Else
                    Dim f02BankIn As New f02BankIn
                    'PAYMENT, BANKOUT: DEFAULT PV DATE
                    If vModule = "PAYV" And vAction = "B" Then
                        f02BankIn.mskBankDate.Text = vTransDate
                    End If
                    f02BankIn.vDocuDate = vDocuDate
                    If FixBankDate = False Then
                        f02BankIn.mskBankDate.Enabled = True
                    Else
                        f02BankIn.mskBankDate.Enabled = False
                    End If
                    f02BankIn.ShowDialog()

                    If vpBankInOut = False Then
                        Bank_Transaction = False
                        Exit Function
                    End If
                End If
            End If

            If vUseFinalBankid Then '[chengwenkai]ST201306-2 1607 03062013 PNLY FOR RECV BANK IN USE THIS NEW SCREEN ,BECAUSE UNDEPOSITED BANK FEATURE
                vFinalBank = vFinalBankid
                vBankId = vFinalBankid
            End If

            vSqlStr = "SELECT LedgerBalance FROM m02Bank WHERE BankId = '" & cls00Regional.String_Filter(vBankId) & "'"
            Dim dblLedgerBalance As Double
            vDs02BankLedger = cls00Connection.getDataSet(vSqlStr, vpConnStr)
            If vDs02BankLedger.Tables(0).Rows.Count <= 0 Then
                If pNoPrompt = False Then Call MsgBox("Bank ID '" & cls00Regional.String_Filter(vBankId) & " DOES NOT EXIST!", vbCritical)
                Bank_Transaction = False
                Exit Function
            Else
                dblLedgerBalance = Val(vDs02BankLedger.Tables(0).Rows(0)!LedgerBalance.ToString)
            End If
            vDs02BankLedger.Clear()
            vDs02BankLedger.Dispose()

            ' Payment
            If vModule = "PAYV" Then
                ' Bank Out
                If vAction = "B" Then
                    If cls02Payv.m02Payv_BankStatus(vReference) = "B" Then
                        If pNoPrompt = False Then MsgBox("The receipt is BANK OUT already!", vbCritical)
                        Bank_Transaction = False
                        Exit Function
                    End If

                    dblLedgerBalance = dblLedgerBalance - vBankAmount
                    ' Bank In
                Else
                    If cls02Payv.m02Payv_BankStatus(vReference) <> "B" Then
                        If pNoPrompt = False Then MsgBox("The receipt is BANK IN already!", vbCritical)
                        Bank_Transaction = False
                        Exit Function
                    End If

                    dblLedgerBalance = dblLedgerBalance + vBankAmount
                End If
            Else    ' RECV
                ' Bank In
                If vAction = "B" Then
                    If cls02Recv.m02Recv_BankStatus(vReference) = "B" Then
                        If pNoPrompt = False Then MsgBox("The receipt is BANK IN already!", vbCritical)
                        Bank_Transaction = False
                        Exit Function
                    End If

                    dblLedgerBalance = dblLedgerBalance + vBankAmount
                    ' Bank Out
                Else
                    If vBatchNo = "" Then '[CHENGWENKAI]ST201305-100 1032 18052013
                        If cls02Recv.m02Recv_BankStatus(vReference) <> "B" Then
                            If pNoPrompt = False Then MsgBox("The receipt is BANK OUT already!", vbCritical)
                            Bank_Transaction = False
                            Exit Function
                        End If
                    End If

                    dblLedgerBalance = dblLedgerBalance - vBankAmount
                End If
            End If
            If vAction = "B" Then
                Using dsT = cls00Connection.getDataSet("SELECT SUM(BaseAmount) as SumAmt from m02BankTransaction 
                                where Reference='" & vReference & "' AND Module='" & vModule & "' and BankId='" & vBankId & "' ")
                    If RowCount(dsT) > 0 Then
                        If Format2Value(GetDsValue(dsT, "SumAmt")) > 0 Then
                            If pNoPrompt = False Then MsgBox(vReference & " is BANK IN already! Please Check the Bank Transaction!", vbCritical)
                            Bank_Transaction = False
                            Exit Function
                        End If
                    End If
                End Using
            End If
            vLedgerBalance = dblLedgerBalance

            If IsDate(vDocuDate) Then
                vDocuDate = "CONVERT(DateTime,'" & FormatDateTime(vDocuDate) & "',103)"
            Else
                vDocuDate = "NULL"
            End If

            vSqlStr = "INSERT INTO m02BankTransaction " &
                            "(BankId, Action, Module, CalendarPeriod, GlPeriod, Reconcile, " &
                            " TransDate, BankDate, Reference, Cheque, " &
                            " PayeeType, PayeeCode, Payee, ChequeCurrency, ChequeAmount, BankAmount,Comments,DocuDate, " &
                            " DebitAmount, CreditAmount, BaseAmount, LedgerBalance) VALUES "
            ' Amend SQL cmd - Put "N" beside the Payee value in order to allow Chinese characters to be inserted to Bank Transaction table.
            vSqlStr = vSqlStr &
                        "('" & vBankId & "'," &
                        "'" & vAction & "', '" & vModule & "'," &
                        " '" & vCalPeriod & "', '" & vGlPeriod & "'," &
                        " 'U',CONVERT(DateTime,'" & vTransDate & "',103)," &
                        " CONVERT(DateTime,'" & vpBankDate & "',103)," &
                        " '" & vReference & "'," &
                        " '" & cls00Regional.String_Filter(vCheque) & "'," &
                        " '',''," &
                        " N'" & cls00Regional.String_Filter(vPayee) & "'," &
                        " '" & vChequeCurrency & "'," &
                        " '" & vChequeAmount & "'," &
                        " '" & vBankAmount & "'," &
                        " N'" & cls00Regional.String_Filter(vComments) & "', " & vDocuDate & ", "


            ' Payment
            If vModule = "PAYV" Then
                ' Bank Out
                If vAction = "B" Then
                    vSqlStr = vSqlStr & " '0', '" & vBankAmount & "',"
                    vSqlStr = vSqlStr & " '" & -vBaseAmount & "'," & "'" & vLedgerBalance & "'" & ")"
                Else
                    ' Bank In
                    vSqlStr = vSqlStr & " '" & vBankAmount & "', '0',"
                    vSqlStr = vSqlStr & " '" & vBaseAmount & "'," & "'" & vLedgerBalance & "'" & ")"
                End If
            Else
                ' Receipt
                ' Bank In
                If vAction = "B" Then
                    vSqlStr = vSqlStr & " '" & vBankAmount & "', '0',"
                    vSqlStr = vSqlStr & " '" & vBaseAmount & "'," & "'" & vLedgerBalance & "'" & ")"
                Else
                    ' Bank Out
                    vSqlStr = vSqlStr & " '0', '" & vBankAmount & "',"
                    vSqlStr = vSqlStr & " '" & -vBaseAmount & "'," & "'" & vLedgerBalance & "'" & ")"
                End If
            End If

            If cls00Connection.UpdateData(vSqlStr, vpConnStr) = False Then MsgBox("insert error")
            If cls00Connection.UpdateData("update m02Bank set LedgerBalance=" & dblLedgerBalance & ", FlowFrom = 'ZS',FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "' WHERE BankId = '" & cls00Regional.String_Filter(vBankId) & "'", vpConnStr) = False Then MsgBox("update ledgerbalance error")
            Bank_Transaction = True
        Catch ex As Exception
            Throw ex
        Finally
            vpBankDateReturn = vpBankDate
            vpBankDate = Date.MinValue
        End Try
    End Function
    'finish
    Function Bank_Exist(ByVal vBank As String) As Boolean
        Try
            Dim vDs02Bank As New DataSet
            vDs02Bank = cls00Connection.getDataSet("SELECT BankId, Bank, Branch, AccountNumber, LedgerCode, SubLedgerCode, ChequePrefix,Currency FROM m02Bank " & " WHERE BankId = '" & cls00Regional.String_Filter(vBank) & "'", vpConnStr)

            If vDs02Bank.Tables(0).Rows.Count <= 0 Then
                Bank_Exist = False
            Else
                vpSearchItem1 = cls00Regional.Nothing_toString(vDs02Bank.Tables(0).Rows(0)!BankId)
                vpSearchItem2 = cls00Regional.Nothing_toString(vDs02Bank.Tables(0).Rows(0)!LedgerCode)
                vpSearchItem3 = cls00Regional.Nothing_toString(vDs02Bank.Tables(0).Rows(0)!SubLedgerCode)
                vpSearchItem4 = cls00Regional.Nothing_toString(vDs02Bank.Tables(0).Rows(0)!ChequePrefix)
                vpSearchItem5 = cls00Regional.Nothing_toString(vDs02Bank.Tables(0).Rows(0)!Currency)
                Bank_Exist = True
            End If
            vDs02Bank.Clear()
            vDs02Bank.Dispose()
        Catch ex As Exception
            MsgBox("<z02Recv.Bank_Exist> " & ex.Message)
            Bank_Exist = False
        End Try
    End Function

    Function BankName_Exist(ByVal vBank As String) As Boolean
        Try
            Dim vDs02Bank As New DataSet
            vDs02Bank = cls00Connection.getDataSet("SELECT BankId, Bank, Branch, AccountNumber, LedgerCode, SubLedgerCode, ChequePrefix,Currency FROM m02Bank " & " WHERE Bank = '" & cls00Regional.String_Filter(vBank) & "'", vpConnStr)

            If vDs02Bank.Tables(0).Rows.Count <= 0 Then
                BankName_Exist = False
            Else
                vpSearchItem1 = cls00Regional.Nothing_toString(vDs02Bank.Tables(0).Rows(0)!BankId)
                vpSearchItem2 = cls00Regional.Nothing_toString(vDs02Bank.Tables(0).Rows(0)!LedgerCode)
                vpSearchItem3 = cls00Regional.Nothing_toString(vDs02Bank.Tables(0).Rows(0)!SubLedgerCode)
                vpSearchItem4 = cls00Regional.Nothing_toString(vDs02Bank.Tables(0).Rows(0)!ChequePrefix)
                vpSearchItem5 = cls00Regional.Nothing_toString(vDs02Bank.Tables(0).Rows(0)!Currency)
                BankName_Exist = True
            End If
            vDs02Bank.Clear()
            vDs02Bank.Dispose()
        Catch ex As Exception
            MsgBox("<z02Recv.BankName_Exist> " & ex.Message)
            BankName_Exist = False
        End Try
    End Function

    'finish
    Function Bank_TempBank(ByVal vBank As String) As Boolean
        Bank_TempBank = False
        Try
            Dim vDs02Bank As New DataSet
            vDs02Bank = cls00Connection.getDataSet("SELECT TempBank FROM m02Bank  WHERE BankId = '" & cls00Regional.String_Filter(vBank) & "'")

            If vDs02Bank.Tables(0).Rows.Count <= 0 Then
                Bank_TempBank = False
            Else
                Bank_TempBank = DBNull2False(vDs02Bank.Tables(0).Rows(0)!TempBank)
            End If
            vDs02Bank.Clear()
            vDs02Bank.Dispose()
        Catch ex As Exception
            MsgBox("<z02Recv.Bank_TempBank> " & ex.Message)
        End Try
    End Function
    'finish
    Function m02Bank_WithCalPeriod(ByVal vModule As String, ByVal vBankId As String) As Boolean
        Try
            Dim vDs02BankWithCalPeriod As New DataSet
            vDs02BankWithCalPeriod = cls00Connection.getDataSet("SELECT RecvWithCalPeriod FROM m02Bank WHERE BankId = '" & cls00Regional.String_Filter(vBankId) & "'", vpConnStr)

            If vDs02BankWithCalPeriod.Tables(0).Rows.Count <= 0 Then
                m02Bank_WithCalPeriod = True
            Else
                If vModule = "PAYV" Then
                    m02Bank_WithCalPeriod = True
                Else
                    m02Bank_WithCalPeriod = cls00Regional.Nothing_toString(vDs02BankWithCalPeriod.Tables(0).Rows(0)!RecvWithCalPeriod)
                End If
            End If
            vDs02BankWithCalPeriod.Clear()
            vDs02BankWithCalPeriod.Dispose()
        Catch ex As Exception
            MsgBox("<z02Recv.m02Bank_WithCalPeriod> " & ex.Message)
            m02Bank_WithCalPeriod = False
        End Try
    End Function
    'finish
    Function Bank_Prefix(ByVal vModule As String, ByVal vBankId As String) As String
        Try
            Dim vDs02BankPrefix As New DataSet
            vDs02BankPrefix = cls00Connection.getDataSet("SELECT RecvPrefix, PayvPrefix FROM m02Bank WHERE BankId = '" & cls00Regional.String_Filter(vBankId) & "'", vpConnStr)
            If vDs02BankPrefix.Tables(0).Rows.Count <= 0 Then
                Bank_Prefix = ""
            Else
                If vModule = "PAYV" Then
                    Bank_Prefix = vDs02BankPrefix.Tables(0).Rows(0)!PayvPrefix.ToString
                Else
                    Bank_Prefix = vDs02BankPrefix.Tables(0).Rows(0)!RecvPrefix.ToString
                End If
            End If
            vDs02BankPrefix.Clear()
            vDs02BankPrefix.Dispose()
        Catch ex As Exception
            MsgBox("<z02Recv.Bank_Prefix> " & ex.Message)
            Bank_Prefix = ""
        End Try
    End Function
    'finish
    Function Bank_ChqFormat(ByVal vBankId As String) As String
        Try
            Dim vDsRecordset As New DataSet
            vDsRecordset = cls00Connection.getDataSet("SELECT ChqFormat FROM m02Bank WHERE BankId = '" & cls00Regional.String_Filter(vBankId) & "'", vpConnStr)
            If vDsRecordset.Tables(0).Rows.Count > 0 Then
                Bank_ChqFormat = cls00Regional.Nothing_toString(vDsRecordset.Tables(0).Rows(0)!ChqFormat)
            Else
                Bank_ChqFormat = ""
            End If
            vDsRecordset.Clone.Clear()
            vDsRecordset.Dispose()
        Catch ex As Exception
            MsgBox("<z02Recv.Bank_Prefix> " & ex.Message)
            Bank_ChqFormat = ""
        End Try
    End Function
    'finish
    Function Bank_Trans_Add(ByVal vBankId As String, ByVal vAction As String, ByVal vModule As String, ByVal vCalPeriod As String, _
                     ByVal vGlPeriod As String, ByVal vTransDate As String, ByVal vReference As String, ByVal vCheque As String, _
                     ByVal vPayee As String, ByVal vChequeCurrency As String, ByVal vChequeAmount As Double, _
                     ByVal vBankAmount As Double, ByVal vBaseAmount As Double, Optional ByVal vDocuDate As String = "", _
                     Optional ByVal vComments As String = "") As Boolean
        Try
            Dim vSqlStr As String

            If IsDate(vDocuDate) Then
                vDocuDate = " CONVERT(DateTime,'" & Left(vDocuDate, 10) & "',103) "
            Else
                vDocuDate = " NULL "
            End If

            If IsDate(vTransDate) Then
                vTransDate = " CONVERT(DateTime,'" & Left(vTransDate, 10) & "',103) "
            Else
                vTransDate = " NULL "
            End If

            vSqlStr = "INSERT INTO m02BankTransaction " & _
                            "(BankId, Action, Module, CalendarPeriod, GlPeriod, Reconcile, " & _
                            " TransDate, BankDate, Reference, Cheque, " & _
                            " PayeeType, PayeeCode, Payee, ChequeCurrency, ChequeAmount, BankAmount,DocuDate, " & _
                            " Comments, DebitAmount, CreditAmount, BaseAmount, LedgerBalance) VALUES "
            '[/ANDREW] 180509 1408 ST0905-27 Amend SQL cmd - Use String_Filter() function to avoid error coz by aphostropy(') char
            ''[/ANDREW] 041208 1029 ST200812-000001 Amend SQL cmd - Put "N" beside the Payee value in order to allow _
            'Chinese characters to be inserted to Bank Transaction table.
            vSqlStr = vSqlStr & _
                        "('" & vBankId & "'," & _
                        "'" & vAction & "', '" & vModule & "'," & _
                        " '" & vCalPeriod & "', '" & vGlPeriod & "'," & _
                        " 'U', " & vTransDate & "," & _
                        " " & vTransDate & "," & _
                        " '" & vReference & "'," & _
                        " '" & cls00Regional.String_Filter(vCheque) & "'," & _
                        " '',''," & _
                        " N'" & cls00Regional.String_Filter(vPayee) & "'," & _
                        " '" & vChequeCurrency & "'," & _
                        " '" & vChequeAmount & "'," & _
                        " '" & vBankAmount & "'," & vDocuDate & ",N'" & cls00Regional.String_Filter(vComments) & "',"
            ''[ANDREW/] ST0812-01 '[ANDREW/] ST0905-27
            '[ANDREW/] ST0812-30

            ' Payment
            If vModule = "PAYV" Then
                ' Bank Out
                If vAction = "B" Then
                    vSqlStr = vSqlStr & " '0', '" & vBankAmount & "',"
                    vSqlStr = vSqlStr & " '" & -vBaseAmount & "'," & "'00'" & ")"
                Else
                    ' Bank In
                    vSqlStr = vSqlStr & " '" & vBankAmount & "', '0',"
                    vSqlStr = vSqlStr & " '" & vBaseAmount & "'," & "'00'" & ")"
                End If
            Else
                ' Receipt
                ' Bank In
                If vAction = "B" Then
                    vSqlStr = vSqlStr & " '" & vBankAmount & "', '0',"
                    vSqlStr = vSqlStr & " '" & vBaseAmount & "'," & "'00'" & ")"

                Else
                    ' Bank Out
                    vSqlStr = vSqlStr & " '0', '" & vBankAmount & "',"
                    vSqlStr = vSqlStr & " '" & -vBaseAmount & "'," & "'00'" & ")"
                End If
            End If

            If cls00Connection.UpdateData(vSqlStr, vpConnStr) = False Then MsgBox("insert error")
            Bank_Trans_Add = True
        Catch ex As Exception
            MsgBox("<z02Bank.Bank_Trans_Add> " & ex.Message)
            Bank_Trans_Add = False
        End Try
    End Function
    'finish
    Public Function InitSqlCode(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", vpConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",bankid) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ','1234567890')"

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
End Class
