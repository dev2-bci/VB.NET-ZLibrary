Imports System.Data.SqlClient
Imports ZLibrary

Public Class z02Tradeline

    Public Function AP_TLTR_Update(ByVal voucherNumber As String, ByVal trustID As String, ByVal docDate As Date, ByVal headerCode As Decimal,
                                   ByVal detLedgerCode As String, ByVal detSubLedgerCode As String,
                                   ByVal currency As String, ByVal exchangeRate As Decimal, ByVal appliedBase As Decimal, ByVal appliedOriginal As Decimal,
                                   ByVal contactType As String, ByVal custCode As String, ByVal custName As String) As Boolean

        Dim jrnv As mdl02Account.mdl02Jrnv = Nothing

        Using dsTR As DataSet = cls00Connection.getDataSet("SELECT A.TrustAccNo, A.VendorVoucherNumber, A.LCID, A.Code, A.TrustID, B.LedgerCode, B.SubLedgerCode, B.ContactType, B.CustCode, B.CustName, B.Currency
                                    FROM m02TrustReceipt A INNER JOIN m02Payable B ON A.VendorVoucherNumber=B.VoucherNumber WHERE TrustID='" & cls00Regional.String_Filter(trustID) & "'")
            If RowCount(dsTR) > 0 Then
                Using dsJrnv As DataSet = cls00Connection.getDataSet("SELECT CODE, PostStatus, VoucherNumber FROM m02Jrnv WHERE DocuType='APIN' AND 
                                                              DocuID='" & cls00Regional.String_Filter(voucherNumber) & "' AND DocuSubType='TRUST-RECEIPT' AND 
                                                              DocuSubID='" & cls00Regional.String_Filter(trustID) & "'")
                    Dim calendarPeriod As String = cls00Regional.Period_Calendar(docDate)
                    If RowCount(dsJrnv) > 0 Then
                        If GetDsValue(dsJrnv, "PostStatus").Equals("P") Then
                            If Not AP_TLTR_Reverse(GetDsValue(dsTR, "LCID"), voucherNumber, trustID) Then Return False
                        End If
                        jrnv = mdl02Account.mdl02Jrnv.GetJrnv(Val(GetDsValue(dsJrnv, "CODE")), vpConnStr)
                    Else
                        jrnv = New mdl02Account.mdl02Jrnv(cls02Jrnv.InitSqlCode("m02Jrnv", "VoucherNumber", "StaffId", vpStaffId, vpConnStr))
                        jrnv.Create()
                        jrnv.VoucherNumber = cls00DocControl.DocControl_Add("JV", vppDocWidthJrnv, calendarPeriod)
                    End If
                End Using

                jrnv.PostStatus = "O"
                jrnv.JournalDate = docDate
                jrnv.CalendarPeriod = cls00Regional.Period_Calendar(jrnv.JournalDate)
                jrnv.GlPeriod = cls00Regional.Period_Accounting(jrnv.CalendarPeriod, False, "")
                jrnv.Comments = "SYSTEM OFFSET FOR TRUST RECEIPT: " & GetDsValue(dsTR, "TrustAccNo")
                jrnv.DocuType = "APIN"
                jrnv.DocuID = voucherNumber
                jrnv.DocuCode = headerCode
                jrnv.DocuSubType = "TRUST-RECEIPT"
                jrnv.DocuSubID = trustID
                jrnv.Save(vpConnStr)

                cls00Connection.UpdateData("DELETE FROM m02JrnvDet WHERE VoucherNumber='" & cls00Regional.String_Filter(jrnv.VoucherNumber) & "'")

                Dim jrnvDet As mdl02Account.mdl02JrnvDet = New mdl02Account.mdl02JrnvDet(cls02Jrnv.InitSqlCode("m02JrnvDet", "RefType", "StaffId", vpStaffId, vpConnStr))
                jrnvDet.Create(jrnv.VoucherNumber, "APIN")

                jrnvDet.RefType = GetDsValue(dsTR, "VendorVoucherNumber")
                jrnvDet.SubType = ""
                jrnvDet.ContactType = GetDsValue(dsTR, "ContactType")
                jrnvDet.CustCode = GetDsValue(dsTR, "CustCode")
                jrnvDet.CustName = GetDsValue(dsTR, "CustName")
                jrnvDet.LedgerCode = GetDsValue(dsTR, "LedgerCode")
                jrnvDet.SubLedgerCode = GetDsValue(dsTR, "SubLedgerCode")
                jrnvDet.LedgerName = cls02COA.COA_LedgerName(jrnvDet.LedgerCode, jrnvDet.SubLedgerCode)
                jrnvDet.Description = "Convert from " & GetDsValue(dsTR, "VendorVoucherNumber") & " to " & voucherNumber
                jrnvDet.Quantity = 1
                jrnvDet.Currency = GetDsValue(dsTR, "Currency")
                jrnvDet.ExchangePL = 0
                jrnvDet.ExchangeRate = exchangeRate
                jrnvDet.CreditBase = 0
                jrnvDet.CreditOriginal = 0
                jrnvDet.DebitBase = appliedBase
                jrnvDet.DebitOriginal = appliedOriginal

                jrnvDet.Save(vpConnStr)

                jrnvDet = New mdl02Account.mdl02JrnvDet(cls02Jrnv.InitSqlCode("m02JrnvDet", "RefType", "StaffId", vpStaffId, vpConnStr))
                jrnvDet.Create(jrnv.VoucherNumber, "DIST")

                jrnvDet.RefType = ""
                jrnvDet.SubType = ""
                jrnvDet.ContactType = contactType
                jrnvDet.CustCode = custCode
                jrnvDet.CustName = custName
                jrnvDet.LedgerCode = detLedgerCode
                jrnvDet.SubLedgerCode = detSubLedgerCode
                jrnvDet.LedgerName = cls02COA.COA_LedgerName(jrnvDet.LedgerCode, jrnvDet.SubLedgerCode)
                jrnvDet.Description = "Convert from " & GetDsValue(dsTR, "VendorVoucherNumber") & " to " & voucherNumber
                jrnvDet.Quantity = 1
                jrnvDet.Currency = currency
                jrnvDet.ExchangePL = 0
                jrnvDet.ExchangeRate = exchangeRate
                jrnvDet.CreditBase = appliedBase
                jrnvDet.CreditOriginal = appliedOriginal
                jrnvDet.DebitBase = 0
                jrnvDet.DebitOriginal = 0

                jrnvDet.Save(vpConnStr)

                Call cls02GL.UpdateHeader(jrnv.VoucherNumber, "JRNV")
                If Not Global.z02Jrnv.m02Jrnv_Update(jrnv.Code, False, New z00DocuKey("", "APIN")) Then
                    Return False
                End If

                Call InsertLCTransaction(GetDsValue(dsTR, "LCID"), docDate, "TLTR", Val(GetDsValue(dsTR, "Code")), GetDsValue(dsTR, "TrustID"), "TR-CONFIRM", voucherNumber, -appliedOriginal, 0, True)
                cls00Connection.UpdateData("UPDATE m02TrustReceipt SET BankVoucherNumber='" & cls00Regional.String_Filter(voucherNumber) & "' WHERE TrustID='" & cls00Regional.String_Filter(trustID) & "'")
            End If
        End Using

        Return True
    End Function

    Public Function AP_TLTR_Reverse(ByVal lcID As String, ByVal voucherNumber As String, ByVal trustID As String) As Boolean

        Dim jrnv As mdl02Account.mdl02Jrnv = Nothing

        Using dsJrnv As DataSet = cls00Connection.getDataSet("SELECT CODE, PostStatus, VoucherNumber FROM m02Jrnv WHERE DocuType='APIN' AND 
                                                              DocuID='" & cls00Regional.String_Filter(voucherNumber) & "' AND DocuSubType='TRUST-RECEIPT' AND 
                                                              DocuSubID='" & cls00Regional.String_Filter(trustID) & "'")
            If RowCount(dsJrnv) > 0 Then
                If GetDsValue(dsJrnv, "PostStatus").Equals("P") Then
                    If Global.z02Jrnv.m02Jrnv_Reverse(Val(GetDsValue(dsJrnv, "Code")), False) Then
                        cls00Connection.UpdateData("DELETE FROM m02JrnvDet WHERE VoucherNumber='" & cls00Regional.String_Filter(GetDsValue(dsJrnv, "VoucherNumber")) & "'")
                        cls00Connection.UpdateData("UPDATE m02Jrnv SET PostStatus='V' WHERE Code=" & Val(GetDsValue(dsJrnv, "Code")))
                    Else
                        Return False
                    End If
                End If
            End If
        End Using

        Call DeleteLCTransaction(lcID, "TLTR", trustID, "TR-CONFIRM", voucherNumber, True)
        cls00Connection.UpdateData("UPDATE m02TrustReceipt SET BankVoucherNumber='' WHERE TrustID='" & cls00Regional.String_Filter(trustID) & "'")

        Return True
    End Function

    Public Function AP_TLIF_Update(ByVal voucherNumber As String, ByVal trustID As String, ByVal docDate As Date, ByVal headerCode As Decimal,
                                   ByVal detLedgerCode As String, ByVal detSubLedgerCode As String,
                                   ByVal currency As String, ByVal exchangeRate As Decimal, ByVal appliedBase As Decimal, ByVal appliedOriginal As Decimal,
                                   ByVal contactType As String, ByVal custCode As String, ByVal custName As String)

        Dim jrnv As mdl02Account.mdl02Jrnv = Nothing

        Using dsTR As DataSet = cls00Connection.getDataSet("SELECT TrustAccNo, VendorVoucherNumber, LCID, Code, TrustID
                                                            FROM m02TrustReceipt WHERE TrustID='" & cls00Regional.String_Filter(trustID) & "'")
            If RowCount(dsTR) > 0 Then
                Using dsJrnv As DataSet = cls00Connection.getDataSet("SELECT CODE, PostStatus, VoucherNumber FROM m02Jrnv WHERE DocuType='APIN' AND 
                                                              DocuID='" & cls00Regional.String_Filter(voucherNumber) & "' AND DocuSubType='INVOICE-FINANCING' AND 
                                                              DocuSubID='" & cls00Regional.String_Filter(trustID) & "'")
                    Dim calendarPeriod As String = cls00Regional.Period_Calendar(docDate)
                    If RowCount(dsJrnv) > 0 Then
                        If GetDsValue(dsJrnv, "PostStatus").Equals("P") Then
                            If Not AP_TLTR_Reverse(GetDsValue(dsTR, "LCID"), voucherNumber, trustID) Then Return False
                        End If
                        jrnv = mdl02Account.mdl02Jrnv.GetJrnv(Val(GetDsValue(dsJrnv, "CODE")), vpConnStr)
                    Else
                        jrnv = New mdl02Account.mdl02Jrnv(cls02Jrnv.InitSqlCode("m02Jrnv", "VoucherNumber", "StaffId", vpStaffId, vpConnStr))
                        jrnv.Create()
                        jrnv.VoucherNumber = cls00DocControl.DocControl_Add("JV", vppDocWidthJrnv, calendarPeriod)
                    End If
                End Using

                jrnv.PostStatus = "O"
                jrnv.JournalDate = docDate
                jrnv.CalendarPeriod = cls00Regional.Period_Calendar(jrnv.JournalDate)
                jrnv.GlPeriod = cls00Regional.Period_Accounting(jrnv.CalendarPeriod, False, "")
                jrnv.Comments = "SYSTEM OFFSET FOR INVOICE FINANCING: " & GetDsValue(dsTR, "TrustAccNo")
                jrnv.DocuType = "APIN"
                jrnv.DocuID = voucherNumber
                jrnv.DocuCode = headerCode
                jrnv.DocuSubType = "INVOICE-FINANCING"
                jrnv.DocuSubID = trustID
                jrnv.Save(vpConnStr)

                cls00Connection.UpdateData("DELETE FROM m02JrnvDet WHERE VoucherNumber='" & cls00Regional.String_Filter(jrnv.VoucherNumber) & "'")

                Dim apBase As Decimal = 0, apOriginal As Decimal = 0

                Using dsAP As DataSet = cls00Connection.getDataSet("SELECT BalanceOriginal, BalanceBase, VoucherNumber, ContactType, CustCode, CustName, LedgerCode, SubLedgerCode, Currency, ExchangeRate 
                                                                    FROM m02Payable WHERE Consolidateno='" & GetDsValue(dsTR, "VendorVoucherNumber") & "' And PostStatus='P'")
                    For i = 0 To RowCount(dsAP) - 1

                        Dim jrnvDetAP As mdl02Account.mdl02JrnvDet = New mdl02Account.mdl02JrnvDet(cls02Jrnv.InitSqlCode("m02JrnvDet", "RefType", "StaffId", vpStaffId, vpConnStr))
                        jrnvDetAP.Create(jrnv.VoucherNumber, "APIN")

                        jrnvDetAP.RefType = GetDsValue(dsAP, "VoucherNumber", i)
                        jrnvDetAP.SubType = ""
                        jrnvDetAP.ContactType = GetDsValue(dsAP, "ContactType", i)
                        jrnvDetAP.CustCode = GetDsValue(dsAP, "CustCode", i)
                        jrnvDetAP.CustName = GetDsValue(dsAP, "CustName", i)
                        jrnvDetAP.LedgerCode = GetDsValue(dsAP, "LedgerCode", i)
                        jrnvDetAP.SubLedgerCode = GetDsValue(dsAP, "SubLedgerCode", i)
                        jrnvDetAP.LedgerName = cls02COA.COA_LedgerName(jrnvDetAP.LedgerCode, jrnvDetAP.SubLedgerCode)
                        jrnvDetAP.Description = "Convert from " & GetDsValue(dsAP, "VoucherNumber", i) & " to " & voucherNumber
                        jrnvDetAP.Quantity = 1
                        jrnvDetAP.Currency = GetDsValue(dsAP, "Currency", i)
                        jrnvDetAP.ExchangePL = 0
                        jrnvDetAP.ExchangeRate = Val(GetDsValue(dsAP, "ExchangeRate", i))
                        jrnvDetAP.CreditBase = 0
                        jrnvDetAP.CreditOriginal = 0
                        jrnvDetAP.DebitOriginal = Val(GetDsValue(dsAP, "BalanceOriginal", i))
                        If appliedOriginal < Val(GetDsValue(dsAP, "BalanceOriginal", i)) Then
                            jrnvDetAP.DebitOriginal = appliedOriginal
                            jrnvDetAP.DebitBase = appliedOriginal * Val(GetDsValue(dsAP, "ExchangeRate", i))
                        Else
                            jrnvDetAP.DebitOriginal = Val(GetDsValue(dsAP, "BalanceOriginal", i))
                            jrnvDetAP.DebitBase = Val(GetDsValue(dsAP, "BalanceBase", i))
                        End If
                        appliedOriginal -= jrnvDetAP.DebitOriginal
                        appliedBase -= jrnvDetAP.DebitBase
                        apOriginal += jrnvDetAP.DebitOriginal
                        apBase += jrnvDetAP.DebitBase


                        jrnvDetAP.Save(vpConnStr)
                    Next

                    Dim jrnvDet As New mdl02Account.mdl02JrnvDet(cls02Jrnv.InitSqlCode("m02JrnvDet", "RefType", "StaffId", vpStaffId, vpConnStr))
                    jrnvDet.Create(jrnv.VoucherNumber, "DIST")

                    jrnvDet.RefType = ""
                    jrnvDet.SubType = ""
                    jrnvDet.ContactType = contactType
                    jrnvDet.CustCode = custCode
                    jrnvDet.CustName = custName
                    jrnvDet.LedgerCode = detLedgerCode
                    jrnvDet.SubLedgerCode = detSubLedgerCode
                    jrnvDet.LedgerName = cls02COA.COA_LedgerName(jrnvDet.LedgerCode, jrnvDet.SubLedgerCode)
                    jrnvDet.Description = "Convert from " & GetDsValue(dsTR, "VendorVoucherNumber") & " to " & voucherNumber
                    jrnvDet.Quantity = 1
                    jrnvDet.Currency = currency
                    jrnvDet.ExchangePL = 0
                    jrnvDet.ExchangeRate = exchangeRate
                    jrnvDet.CreditBase = apBase
                    jrnvDet.CreditOriginal = apOriginal
                    jrnvDet.DebitBase = 0
                    jrnvDet.DebitOriginal = 0

                    jrnvDet.Save(vpConnStr)

                End Using

                Call cls02GL.UpdateHeader(jrnv.VoucherNumber, "JRNV")
                If Not Global.z02Jrnv.m02Jrnv_Update(jrnv.Code, False, New z00DocuKey("", "APIN")) Then
                    Return False
                End If

                Call InsertLCTransaction(GetDsValue(dsTR, "LCID"), docDate, "TLTR", Val(GetDsValue(dsTR, "Code")), GetDsValue(dsTR, "TrustID"), "TR-CONFIRM", voucherNumber, -apOriginal, 0, True)
                cls00Connection.UpdateData("UPDATE m02TrustReceipt SET BankVoucherNumber='" & cls00Regional.String_Filter(voucherNumber) & "' WHERE TrustID='" & cls00Regional.String_Filter(trustID) & "'")
            End If
        End Using

        Return True
    End Function

    Public Function AP_TLIF_Reverse(ByVal lcID As String, ByVal voucherNumber As String, ByVal trustID As String)
        Dim jrnv As mdl02Account.mdl02Jrnv = Nothing

        Using dsJrnv As DataSet = cls00Connection.getDataSet("SELECT CODE, PostStatus, VoucherNumber FROM m02Jrnv WHERE DocuType='APIN' AND 
                                                              DocuID='" & cls00Regional.String_Filter(voucherNumber) & "' AND DocuSubType='INVOICE-FINANCING' AND 
                                                              DocuSubID='" & cls00Regional.String_Filter(trustID) & "'")
            If RowCount(dsJrnv) > 0 Then
                If GetDsValue(dsJrnv, "PostStatus").Equals("P") Then
                    If Global.z02Jrnv.m02Jrnv_Reverse(Val(GetDsValue(dsJrnv, "Code")), False) Then
                        cls00Connection.UpdateData("DELETE FROM m02JrnvDet WHERE VoucherNumber='" & cls00Regional.String_Filter(GetDsValue(dsJrnv, "VoucherNumber")) & "'")
                        cls00Connection.UpdateData("UPDATE m02Jrnv SET PostStatus='V' WHERE Code=" & Val(GetDsValue(dsJrnv, "Code")))
                    Else
                        Return False
                    End If
                End If
            End If
        End Using

        Call DeleteLCTransaction(lcID, "TLTR", trustID, "TR-CONFIRM", voucherNumber, True)
        cls00Connection.UpdateData("UPDATE m02TrustReceipt SET BankVoucherNumber='' WHERE TrustID='" & cls00Regional.String_Filter(trustID) & "'")

        Return True
    End Function

    Public Sub InsertLCTransaction(ByVal lcID As String, ByVal transDate As Date, ByVal docuType As String, ByVal docuCode As Decimal,
                                   ByVal docuID As String, ByVal docuSubType As String, ByVal docuSubID As String, ByVal amount As Decimal, ByVal paidAmount As Decimal,
                                   ByVal recalculateTrans As Boolean)
        Dim strSql As String = "INSERT INTO m02LCTransaction(LCID, TransDate, DocuType, DocuCode, DocuID, DocuSubType, DocuSubID, Amount, PaidAmount, EntryStaff, EntryDate, LastAddEditStaff, LastAddEditDate) 
                                                          Values(@LCID, @TransDate, @DocuType, @DocuCode, @DocuID, @DocuSubType, @DocuSubID, @Amount, @PaidAmount, @StaffID, GetDate(), @StaffID, GetDate())"

        ' Establish Connection 
        Dim conn As New SqlConnection(vpConnStr)
        conn.Open()

        Dim dsFieldLength As New DataSet
        dsFieldLength = pGetTableFields("m02LCTransaction", vpConnStr)

        ' Create Command  
        Dim cmdSql As SqlCommand = conn.CreateCommand()
        cmdSql.CommandText = strSql

        ' Add Command Parameters 
        cmdSql.Parameters.Add(New SqlParameter("@LCID", SqlDbType.NVarChar)).Value = Strings.Left(lcID, pGetFieldLength(dsFieldLength, "LCID"))
        cmdSql.Parameters.Add(New SqlParameter("@TransDate", SqlDbType.DateTime)).Value = transDate
        cmdSql.Parameters.Add(New SqlParameter("@DocuType", SqlDbType.NVarChar)).Value = Strings.Left(docuType, pGetFieldLength(dsFieldLength, "DocuType"))
        cmdSql.Parameters.Add(New SqlParameter("@DocuCode", SqlDbType.Decimal)).Value = docuCode
        cmdSql.Parameters.Add(New SqlParameter("@DocuID", SqlDbType.NVarChar)).Value = Strings.Left(docuID, pGetFieldLength(dsFieldLength, "DocuID"))
        cmdSql.Parameters.Add(New SqlParameter("@DocuSubType", SqlDbType.NVarChar)).Value = Strings.Left(docuSubType, pGetFieldLength(dsFieldLength, "DocuSubType"))
        cmdSql.Parameters.Add(New SqlParameter("@DocuSubID", SqlDbType.NVarChar)).Value = Strings.Left(docuSubID, pGetFieldLength(dsFieldLength, "DocuSubID"))
        cmdSql.Parameters.Add(New SqlParameter("@Amount", SqlDbType.Decimal)).Value = amount
        cmdSql.Parameters.Add(New SqlParameter("@PaidAmount", SqlDbType.Decimal)).Value = paidAmount
        cmdSql.Parameters.Add(New SqlParameter("@StaffID", SqlDbType.NVarChar)).Value = Strings.Left(vpStaffId, pGetFieldLength(dsFieldLength, "EntryStaff"))

        ' Execute Query
        cmdSql.ExecuteNonQuery()
        Call cls07Maintain.EventLog_Insert(vpStaffId, "TRLE", lcID, "ADD", Now, 0, 0, 0, 0, docuType & "-" & docuID & vbCrLf & docuSubType & "-" & docuSubID & vbCrLf & "Amount: " & Format2Num(amount, 2) & "  Paid Amount: " & Format2Num(paidAmount, 2), 0)

        If recalculateTrans Then Call RecalculateLCTransaction(lcID)
    End Sub

    Public Sub DeleteLCTransaction(ByVal lcID As String, ByVal docuType As String,
                                   ByVal docuID As String, ByVal docuSubType As String, ByVal docuSubID As String,
                                   ByVal recalculateTrans As Boolean)

        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT CODE FROM m02LCTransaction WHERE LCID='" & cls00Regional.String_Filter(lcID) & "' AND DocuType='" & cls00Regional.String_Filter(docuType) & "' AND
                                    DocuID='" & cls00Regional.String_Filter(docuID) & "' AND DocuSubType='" & cls00Regional.String_Filter(docuSubType) & "' AND DocuSubID='" & cls00Regional.String_Filter(docuSubID) & "'")
            For i = 0 To RowCount(dsTmp) - 1
                Call DeleteLCTransaction(lcID, Val(GetDsValue(dsTmp, "Code", i)), recalculateTrans)
            Next
        End Using
    End Sub

    Public Sub DeleteLCTransaction(ByVal lcID As String, ByVal code As Decimal, ByVal recalculateTrans As Boolean)

        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT DocuType, DocuID, DocuSubType, DocuSubID, Amount, PaidAmount FROM m02LCTransaction WHERE CODE=" & code)
            If RowCount(dsTmp) > 0 Then
                Call cls07Maintain.EventLog_Insert(vpStaffId, "TRLE", lcID, "DELETE", Now, 0, 0, 0, 0, GetDsValue(dsTmp, "DocuType") & "-" & GetDsValue(dsTmp, "DocuID") & vbCrLf & GetDsValue(dsTmp, "DocuSubType") & "-" & GetDsValue(dsTmp, "DocuSubID") & vbCrLf & "Amount: " & Format2Num(Val(GetDsValue(dsTmp, "Amount")), 2) & "  Paid Amount: " & Format2Num(Val(GetDsValue(dsTmp, "PaidAmount")), 2), 0)
            End If
        End Using
        cls00Connection.UpdateData("DELETE FROM m02LCTransaction WHERE Code=" & code)

        If recalculateTrans Then Call RecalculateLCTransaction(lcID)
    End Sub

    Public Sub RecalculateLCTransaction(ByVal lcID As String)

        Dim isFinish As Boolean = True
        Dim origBalance As Decimal = 0
        Dim status As String = "C"
        Dim adjustAmount As Decimal = 0
        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT SUM(Amount) As Balance, COUNT(1) As TtlCount, SUM(CASE WHEN DocuSubType='EXPIRED' THEN 1 ELSE 0 END) As TtlExpired, SUM(CASE WHEN DocuType='TLLC' And DocuSubType='LC-CONFIRM' THEN 1 ELSE 0 END) As TtlLCConfim FROM m02LCTransaction WHERE LCID='" & cls00Regional.String_Filter(lcID) & "'")
            If RowCount(dsTmp) > 0 Then
                origBalance = Val(GetDsValue(dsTmp, "Balance"))
                If Val(GetDsValue(dsTmp, "TtlCount")) = 0 OrElse origBalance <> 0 Then
                    isFinish = False
                End If
                If Val(GetDsValue(dsTmp, "TtlExpired")) > 0 Then
                    status = "E"
                End If
                If Val(GetDsValue(dsTmp, "TtlLCConfim")) <= 0 Then
                    status = "O"
                End If
            End If
        End Using

        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT SUM(Amount*-1) As Amount, SUM(PaidAmount) As PaidAmount, DocuID FROM m02LCTransaction 
                                                             WHERE LCID='" & cls00Regional.String_Filter(lcID) & "' And DocuType IN ('TLTR', 'TLPV') GROUP BY DocuID")
            If RowCount(dsTmp) > 0 Then
                For i = 0 To RowCount(dsTmp) - 1
                    If Val(GetDsValue(dsTmp, "Amount", i)) <> Val(GetDsValue(dsTmp, "PaidAmount", i)) Then isFinish = False
                    cls00Connection.UpdateData("UPDATE m02TrustReceipt SET BalanceAmount=" & Val(GetDsValue(dsTmp, "Amount", i)) - Val(GetDsValue(dsTmp, "PaidAmount", i)) & " WHERE TrustID='" & GetDsValue(dsTmp, "DocuID", i) & "'")
                Next
            Else isFinish = False
            End If
        End Using

        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT SUM(Amount) As AdjustAmount FROM m02LCTransaction
                                                             WHERE LCID='" & cls00Regional.String_Filter(lcID) & "' And DocuType='TLLC' And DocuSubType='ADJUST'")
            If RowCount(dsTmp) > 0 Then
                adjustAmount = Val(GetDsValue(dsTmp, "AdjustAmount"))
            End If
        End Using

        If isFinish Then
            cls00Connection.UpdateData("UPDATE m02LetterCredit SET LCStatus='F', OrigBalance=" & origBalance & ", AdjustAmount=" & adjustAmount & " WHERE LCID='" & cls00Regional.String_Filter(lcID) & "'")
        Else
            cls00Connection.UpdateData("UPDATE m02LetterCredit SET LCStatus='" & status & "', OrigBalance=" & origBalance & ", AdjustAmount=" & adjustAmount & " WHERE LCID='" & cls00Regional.String_Filter(lcID) & "'")
        End If
    End Sub

    Public Sub ProcessExpiredLC(ByVal tradelineID As String)
        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT LCID, Code, ActualExpiredDate FROM m02LetterCredit WHERE TradelineID='" & cls00Regional.String_Filter(tradelineID) & "' And LCStatus='C' And ActualExpiredDate<=CONVERT(DATE, GETDATE()) And LCType='LC'")
            For i = 0 To RowCount(dsTmp) - 1
                Call RecalculateLCTransaction(GetDsValue(dsTmp, "LCID", i))
                Dim origBalance As Decimal = Val(cls00Common.pGetFiledValue("m02LetterCredit", "OrigBalance", "Code", Val(GetDsValue(dsTmp, "Code", i)), vpConnStr))
                Call InsertLCTransaction(GetDsValue(dsTmp, "LCID", i), CDate(GetDsValue(dsTmp, "ActualExpiredDate", i)), "TLLC", Val(GetDsValue(dsTmp, "Code", i)), GetDsValue(dsTmp, "LCID", i), "EXPIRED", "", -origBalance, 0, True)
            Next
        End Using
    End Sub

    Public Function CreditBalance(ByVal tradelineID As String， ByVal calDate As Date) As Decimal

        Dim balance As Decimal = 0
        Dim creditBase As Decimal = 0

        Using dsTL As DataSet = cls00Connection.getDataSet("SELECT FacilityCurr, CreditLimit FROM m02Tradeline WHERE TradelineID='" & cls00Regional.String_Filter(tradelineID) & "'")
            If RowCount(dsTL) > 0 Then
                Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT A.OrigCurrency, SUM(B.Amount) As LCBalance, (SUM(CASE WHEN B.DocuType='TLTR' AND B.DocuSubType='TR-CONFIRM' THEN -B.Amount ELSE 0 END) - SUM(B.PaidAmount)) As TRBalance FROM m02LetterCredit A INNER JOIN m02LCTransaction B ON A.LCID=B.LCID 
                                                             WHERE A.TradelineID='" & cls00Regional.String_Filter(tradelineID) & "' AND A.LCStatus IN ('C', 'E') GROUP BY A.OrigCurrency")
                    For i = 0 To RowCount(dsTmp) - 1
                        creditBase += cls00Regional.Currency_Rate(GetDsValue(dsTmp, "OrigCurrency", i), Year(calDate), Month(calDate), "") * (Val(GetDsValue(dsTmp, "LCBalance", i)) + Val(GetDsValue(dsTmp, "TRBalance", i)))
                    Next
                End Using

                Dim exRate As Decimal = cls00Regional.Currency_Rate(GetDsValue(dsTL, "FacilityCurr"), Year(calDate), Month(calDate), "")
                balance = Val(GetDsValue(dsTL, "CreditLimit")) - creditBase / exRate
            End If
        End Using

        Return balance

    End Function

    Public Sub PAYV_TrustReceiptUpdate(ByVal voucherNumber As String, ByVal trustID As String, ByVal docDate As Date, ByVal amount As Decimal)
        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT Code, LCID FROM m02TrustReceipt WHERE TrustID='" & cls00Regional.String_Filter(trustID) & "'")
            If RowCount(dsTmp) > 0 Then
                Call InsertLCTransaction(GetDsValue(dsTmp, "LCID"), docDate, "TLPV", Val(GetDsValue(dsTmp, "Code")), trustID, "PAID", voucherNumber, 0, amount, True)
            End If
        End Using
    End Sub

    Public Sub PAYV_TrustReceiptReverse(ByVal voucherNumber As String, ByVal trustID As String)
        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT Code, LCID FROM m02TrustReceipt WHERE TrustID='" & cls00Regional.String_Filter(trustID) & "'")
            If RowCount(dsTmp) > 0 Then
                Call DeleteLCTransaction(GetDsValue(dsTmp, "LCID"), "TLPV", trustID, "PAID", voucherNumber, True)
            End If
        End Using
    End Sub

End Class
